import ExcelJS from 'exceljs';

import { parseHQData } from './calcParser.js';

const rainbowColors = [
  "FFFF0000", // Red
  "FFFF7F00", // Orange
  "FFFFFF00", // Yellow
  "FF00FF00", // Green
  "FF0000FF", // Blue
  "FF4B0082", // Indigo
  "FF9400D3"  // Violet
];

const getTodayColor = () => {
  const day = new Date().getDay();
  return rainbowColors[day];
};

export const QUANTITY_SUMMARY_ROWS = {
  unitVolume: 4,
  totalCementWeight: 5,
  totalDrillDepth: 6,
};

export const getQuantityRowFormulas = (rowNumber) => ({
  totalDepth: `SUM(C${rowNumber}:F${rowNumber})`,
  cementBags: `I${rowNumber}*200/40`,
  totalVolume: `G${rowNumber}*$L$${QUANTITY_SUMMARY_ROWS.unitVolume}`,
});

// 페이지 복사 (exceljs 기반, 스타일/병합 포함)
const copyPageExcelJs = (ws, srcStart, dstStart, pageRows) => {
  // 1. 행 높이, 셀 값 및 스타일 복사
  for (let r = 0; r < pageRows; r++) {
    const srcRow = ws.getRow(srcStart + r);
    const dstRow = ws.getRow(dstStart + r);
    
    // 숨겨져 있던 행일 수 있으므로 반드시 표시
    dstRow.hidden = false;
    dstRow.height = srcRow.height;
    
    srcRow.eachCell({ includeEmpty: true }, (cell, colNumber) => {
      const newCell = dstRow.getCell(colNumber);
      
      if (cell.type === ExcelJS.ValueType.Formula) {
        let formulaStr = cell.formula || cell.sharedFormula;
        if (formulaStr) {
          const rowDiff = dstStart - srcStart;
          // 수식 내의 행 번호를 페이지 복사에 맞춰 이동 (예: D77 -> D148)
          formulaStr = formulaStr.replace(/([A-Z]+)(\d+)/g, (match, col, num) => {
            return col + (parseInt(num) + rowDiff);
          });
          newCell.value = { formula: formulaStr, result: cell.result };
        } else {
          newCell.value = cell.value;
        }
      } else {
        newCell.value = cell.value;
      }
      
      newCell.style = cell.style; 
      
      if (r >= 4) { // 5번째 줄(데이터 행)부터 아래 전체를 지울 때, 입력칸만 지움
        // 1(연번), 7(천공계), 9~12(시멘트/약액 수식) 제외. 2~6, 8(공번), 13(루베 수식/입력) 지움
        if ([2,3,4,5,6, 8, 13].includes(colNumber)) {
          newCell.value = null;
        }
      }
    });
    dstRow.commit();
  }

  // 2. 병합 셀(Merges) 복사
  // ws.model.merges 는 ['A1:C1', ...] 형태의 배열
  const mergesToCopy = [];
  if (ws.model && ws.model.merges) {
    ws.model.merges.forEach(mergeRange => {
      // mergeRange 예: "A1:C2"
      // parse it
      const [start, end] = mergeRange.split(':');
      const startCol = start.match(/[A-Z]+/)[0];
      const startRow = parseInt(start.match(/[0-9]+/)[0]);
      
      let endCol = startCol, endRow = startRow;
      if (end) {
        endCol = end.match(/[A-Z]+/)[0];
        endRow = parseInt(end.match(/[0-9]+/)[0]);
      }

      if (startRow >= srcStart && endRow < srcStart + pageRows) {
        const newStartRow = startRow - srcStart + dstStart;
        const newEndRow = endRow - srcStart + dstStart;
        mergesToCopy.push(`${startCol}${newStartRow}:${endCol}${newEndRow}`);
      }
    });
  }

  mergesToCopy.forEach(m => {
    try {
      ws.mergeCells(m);
    } catch(e) {
      // 이미 병합된 경우 무시
    }
  });
};

export const generateDailyReport = async ({ fileData, drillCount, groutCount, holeNumbers, flowSheet }) => {
  try {
    const wb = new ExcelJS.Workbook();
    let isContinuing = false;

    // 1. ArrayBuffer로 Workbook 로드
    // 업로드된 파일이 "현장일보"인지 "본사 산출서"인지 확인
    // (템플릿이 없는 파일이면 public/template.xlsx 사용)
    const uploadedWb = new ExcelJS.Workbook();
    await uploadedWb.xlsx.load(fileData.buffer);
    
    let hasTemplate = false;
    uploadedWb.eachSheet((sheet) => {
      if (sheet.name === "작업일보") hasTemplate = true;
    });

    if (hasTemplate) {
      // 누적 작성
      await wb.xlsx.load(fileData.buffer);
      isContinuing = true;
    } else {
      // 최초 작성 -> 서버에서 템플릿 로드
      const res = await fetch('/template.xlsx');
      const ab = await res.arrayBuffer();
      await wb.xlsx.load(ab);
    }

    let wsDaily = wb.getWorksheet("작업일보");

    // [템플릿 자동 복구 로직]: 사용자가 실수로 첫 번째 줄(row 6, row 77)의 수식을 지운 경우, 아래 줄에서 복사해서 살려냄
    [6, 77].forEach(startRow => {
      for (let c of [9, 10, 11, 12]) {
        const firstCell = wsDaily.getRow(startRow).getCell(c);
        const secondCell = wsDaily.getRow(startRow + 1).getCell(c);
        if (firstCell.type !== ExcelJS.ValueType.Formula && secondCell.type === ExcelJS.ValueType.Formula) {
          let formulaStr = secondCell.formula || secondCell.sharedFormula;
          if (formulaStr) {
            formulaStr = formulaStr.replace(/([A-Z]+)(\d+)/g, (match, col, num) => {
              return col + (parseInt(num) - 1); // 한 줄 위로 수식 이동
            });
            firstCell.value = { formula: formulaStr, result: 0 };
          }
        }
      }
    });
    
    // 2. 마지막 페이지(작업일보 헤더 위치) 찾기
    let lastPageStartRow = 1; // 1-based
    wsDaily.eachRow((row, rowNumber) => {
      const cellValue = row.getCell(1).text;
      if (cellValue && cellValue.includes("작업일보")) {
        lastPageStartRow = rowNumber;
      }
    });

    const pageRows = 71; // 템플릿의 1페이지 라인 수

    // 기존에 있던 수식 제거 로직 삭제 (합계 수식 유지)

    // 최초 작성 시: 업로드된 원본 산출서(uploadedWb) 파싱하여 산출서 데이터 생성
    let wsCalc = wb.getWorksheet("산출서");
    
    // 템플릿의 과거 데이터 클리어 (2번째 줄부터)
    wsCalc.eachRow((row, rowNumber) => {
      if (rowNumber >= 2) {
        row.eachCell((cell) => {
          cell.value = null;
          cell.style = { ...cell.style, fill: { type: 'pattern', pattern: 'none' } }; // 색상 초기화
        });
      }
    });

    // 본사 산출서 파싱!
    const hqData = await parseHQData(uploadedWb);
    let { holeList } = hqData;

    // 동적 m당 루베 계산 (사용자가 팝업에서 확인/수정한 전체 루베 ÷ 전체 천공m)
    // 값이 없을 경우를 대비해 기본값 0.143 (일반적인 평균값) 사용
    const dynamicUnitVolume = (fileData.totalVolume && fileData.totalDepth)
      ? (fileData.totalVolume / fileData.totalDepth)
      : 0.143;

    if (fileData?.startHole) {
      const startIndex = holeList.findIndex(h => h.holeId === fileData.startHole);
      if (startIndex !== -1) {
        holeList = [...holeList.slice(startIndex), ...holeList.slice(0, startIndex)];
      }
    }

    // 파싱된 공번 리스트를 산출서(2시트)에 쭈르륵 입력
    // 안내 문구 삽입 (K열 2행)
    wsCalc.getRow(2).getCell(11).value = "구간별 빔 번호를 기재해 두었습니다. 현장에서 번호를 확인하신 후 작성해 주시기 바랍니다";

    // 현장 요약 정보 타이틀 세팅 (K열 4,5,6행)
    wsCalc.getRow(QUANTITY_SUMMARY_ROWS.unitVolume).getCell(11).value = "m당 루베";
    wsCalc.getRow(QUANTITY_SUMMARY_ROWS.totalCementWeight).getCell(11).value = "전체 시멘트양";
    wsCalc.getRow(QUANTITY_SUMMARY_ROWS.totalDrillDepth).getCell(11).value = "전체 천공m";

    // 단위 세팅 (M열 4,5,6행)
    wsCalc.getRow(QUANTITY_SUMMARY_ROWS.unitVolume).getCell(13).value = "㎥";
    wsCalc.getRow(QUANTITY_SUMMARY_ROWS.totalCementWeight).getCell(13).value = "kg";
    wsCalc.getRow(QUANTITY_SUMMARY_ROWS.totalDrillDepth).getCell(13).value = "m";

    let totalDrillDepth = 0;
    let totalCementWeight = 0;

    let lastInterval = '';
    holeList.forEach((hole, idx) => {
      const rowNumber = idx + 2;
      const row = wsCalc.getRow(rowNumber);
      
      const soil = typeof hole.soilDepth === 'number' ? hole.soilDepth : 0;
      const weatheredRock = typeof hole.weatheredRockDepth === 'number' ? hole.weatheredRockDepth : 0;
      const softRock = typeof hole.softRockDepth === 'number' ? hole.softRockDepth : 0;
      const hardRock = typeof hole.hardRockDepth === 'number' ? hole.hardRockDepth : 0;
      const totalDepth = soil + weatheredRock + softRock + hardRock;
      
      const totalVolumeRaw = totalDepth * dynamicUnitVolume;
      const totalVolume = Math.round(totalVolumeRaw * 100) / 100; // 소수점 2째자리 반올림
      const cementBagsRaw = totalVolume * 5;
      const cementBags = Math.round(cementBagsRaw * 10) / 10; // 소수점 1째자리 반올림

      totalDrillDepth += totalDepth;
      totalCementWeight += (cementBags * 40);

      let displayHole = ''; // 기본적으로 빈칸
      if (hole.interval && hole.interval !== lastInterval) {
        displayHole = hole.interval; // 구간 정보만 표시 (예: "1~33")
        lastInterval = hole.interval;
      }

      row.getCell(1).value = displayHole;
      row.getCell(2).value = idx + 1;
      row.getCell(3).value = soil;
      row.getCell(4).value = weatheredRock;
      row.getCell(5).value = hardRock;
      row.getCell(6).value = softRock;
      const formulas = getQuantityRowFormulas(rowNumber);
      row.getCell(7).value = { formula: formulas.totalDepth, result: totalDepth };
      row.getCell(8).value = { formula: formulas.cementBags, result: cementBags };
      row.getCell(9).value = { formula: formulas.totalVolume, result: totalVolume };

      row.commit();
    });

    // 요약 정보 값 입력 (L열 4,5,6행)
    wsCalc.getRow(QUANTITY_SUMMARY_ROWS.unitVolume).getCell(12).value = Math.round(dynamicUnitVolume * 1000) / 1000;
    wsCalc.getRow(QUANTITY_SUMMARY_ROWS.totalCementWeight).getCell(12).value = Math.round(totalCementWeight * 10) / 10;
    wsCalc.getRow(QUANTITY_SUMMARY_ROWS.totalDrillDepth).getCell(12).value = Math.round(totalDrillDepth * 10) / 10;

    // holeList(메모리)에서 공번(holeId)으로 데이터를 찾는 헬퍼 함수
    const getHoleData = (holeId) => {
      let foundData = { soil: 0, weatheredRock: 0, softRock: 0, hardRock: 0, depth: 0, cement: 0, grout: 0 };
      const hole = holeList.find(h => String(h.holeId) === String(holeId));
      if (hole) {
        foundData.soil = typeof hole.soilDepth === 'number' ? hole.soilDepth : 0;
        foundData.weatheredRock = typeof hole.weatheredRockDepth === 'number' ? hole.weatheredRockDepth : 0;
        foundData.softRock = typeof hole.softRockDepth === 'number' ? hole.softRockDepth : 0;
        foundData.hardRock = typeof hole.hardRockDepth === 'number' ? hole.hardRockDepth : 0;
        foundData.depth = foundData.soil + foundData.weatheredRock + foundData.softRock + foundData.hardRock;
        
        const totalVolumeRaw = foundData.depth * dynamicUnitVolume;
        const totalVolume = Math.round(totalVolumeRaw * 100) / 100;
        foundData.grout = totalVolume;
        foundData.cement = Math.round(foundData.grout * 5 * 10) / 10;
      }
      return foundData;
    };

    // 3. 페이지별 데이터, 공사명, 날짜 기입
    const drilledHoles = holeNumbers.slice(0, drillCount);
    const groutedHoles = holeNumbers.slice(0, groutCount);
    const maxRows = Math.max(drilledHoles.length, groutedHoles.length);
    
    // 항상 최소 2페이지(오늘, 내일)는 생성. 데이터가 많으면 추가 생성 (1페이지당 50줄)
    const dataRowsPerPage = 50;
    const pagesNeeded = Math.max(2, Math.ceil(maxRows / dataRowsPerPage));
    
    let baseStartRow = 1;
    if (isContinuing) {
      baseStartRow = lastPageStartRow + pageRows;
    }

    let reportDate = '';

    for (let p = 0; p < pagesNeeded; p++) {
      const pageStartRow = baseStartRow + (p * pageRows);
      
      // 페이지 양식 준비
      if (isContinuing) {
        copyPageExcelJs(wsDaily, lastPageStartRow, pageStartRow, pageRows);
      } else {
        if (p >= 2) {
          // 템플릿에 없는 3페이지 이상이 필요하면 1페이지를 복사해서 만듦
          copyPageExcelJs(wsDaily, 1, pageStartRow, pageRows);
        } else {
          // 기본 템플릿의 1, 2페이지(1~142행)인 경우: 입력칸만 초기화하고 수식 열은 유지
          for (let r = 0; r < dataRowsPerPage; r++) {
            const row = wsDaily.getRow(pageStartRow + 5 + r);
            // 1(연번), 7(천공계), 9~12(시멘트/약액 수식) 유지
            [2,3,4,5,6, 8, 13].forEach(c => {
              row.getCell(c).value = null; // 사용자 입력 열만 지움
            });
          }
        }
      }
      
      // [템플릿 자동 복구 로직]: 그라우팅 사용자재 현황 (금일, 누계) 수식 복구
      const sumRowIdx = pageStartRow + 55; // 기준 56행
      const matRowStart = pageStartRow + 61; // 기준 62행
      
      // 시멘트 (Row 62)
      wsDaily.getRow(matRowStart).getCell(11).value = { formula: `I${sumRowIdx}`, result: 0 };
      wsDaily.getRow(matRowStart).getCell(12).value = { formula: `SUM(J${matRowStart}:K${matRowStart})`, result: 0 };
      
      // cgm 7호 (Row 63)
      wsDaily.getRow(matRowStart + 1).getCell(11).value = { formula: `J${sumRowIdx}`, result: 0 };
      wsDaily.getRow(matRowStart + 1).getCell(12).value = { formula: `SUM(J${matRowStart + 1}:K${matRowStart + 1})`, result: 0 };
      
      // cgm 8호 (Row 64)
      wsDaily.getRow(matRowStart + 2).getCell(11).value = { formula: `K${sumRowIdx}`, result: 0 };
      wsDaily.getRow(matRowStart + 2).getCell(12).value = { formula: `SUM(J${matRowStart + 2}:K${matRowStart + 2})`, result: 0 };
      
      // 합성실리카 (Row 65)
      wsDaily.getRow(matRowStart + 3).getCell(11).value = { formula: `L${sumRowIdx}`, result: 0 };
      wsDaily.getRow(matRowStart + 3).getCell(12).value = { formula: `SUM(J${matRowStart + 3}:K${matRowStart + 3})`, result: 0 };

      // [템플릿 자동 복구 로직]: 테두리 누락 복구 (합성실리카, 주입플랜트 글자가 길어서 테두리를 덮는 현상 방지)
      const borderFixRows = [pageStartRow + 64, pageStartRow + 68]; // Row 65, Row 69
      borderFixRows.forEach(r => {
        [8, 9, 10, 11, 12, 13].forEach(c => {
          const cell = wsDaily.getRow(r).getCell(c);
          cell.border = {
            top: { style: 'thin' }, left: { style: 'thin' },
            bottom: { style: 'thin' }, right: { style: 'thin' }
          };
          // 품명 칸(8열) 글자가 길어서 선을 가리는 문제 해결
          if (c === 8) {
            cell.alignment = { ...cell.alignment, shrinkToFit: true };
            cell.font = { ...cell.font, size: 9 };
          }
        });
      });

      // [템플릿 자동 복구 로직]: 인쇄 영역 점선 -> 실선 표시를 위한 수동 페이지 나누기 추가
      wsDaily.getRow(pageStartRow + pageRows - 1).addPageBreak();

      // 날짜 계산 (p일 뒤)
      const pageDate = new Date();
      pageDate.setDate(pageDate.getDate() + p);
      const dayNames = ['일요일', '월요일', '화요일', '수요일', '목요일', '금요일', '토요일'];
      const formattedDate = `${pageDate.getFullYear()}년 ${pageDate.getMonth() + 1}월 ${pageDate.getDate()}일 ${dayNames[pageDate.getDay()]}`;
      if (p === 0) reportDate = formattedDate;

      // 공사명 및 날짜 기입 (2번째 줄)
      const projectName = fileData?.projectName || '';
      if (projectName) {
        wsDaily.getCell(`A${pageStartRow + 1}`).value = `   공사명 : ${projectName}`;
      }
      wsDaily.getCell(`K${pageStartRow + 1}`).value = formattedDate;

      // 데이터 채우기
      const startIdx = p * dataRowsPerPage;
      const endIdx = Math.min(startIdx + dataRowsPerPage, maxRows);
      
      for (let i = startIdx; i < endIdx; i++) {
        const rIndex = i - startIdx;
        const row = wsDaily.getRow(pageStartRow + 5 + rIndex);
        
        if (i < drilledHoles.length) {
          const holeId = drilledHoles[i];
          const hData = getHoleData(holeId);
          row.getCell(1).value = i + 1; // 연번
          row.getCell(2).value = holeId;
          row.getCell(3).value = hData.soil;
          row.getCell(4).value = hData.weatheredRock;
          row.getCell(5).value = hData.hardRock;
          row.getCell(6).value = hData.softRock;
          row.getCell(7).value = hData.depth;
        }

        if (i < groutedHoles.length) {
          const holeId = groutedHoles[i];
          const hData = getHoleData(holeId);
          row.getCell(8).value = holeId;
          row.getCell(9).value = hData.cement;
          row.getCell(13).value = hData.grout;
        }
        row.commit();
      }
    }

    // 작업일보(Sheet 1)에서 현재 작성한 페이지들만 인쇄 영역 지정
    const totalGeneratedRows = (baseStartRow - 1) + (pagesNeeded * pageRows);
    wsDaily.pageSetup.printArea = `A1:M${totalGeneratedRows}`;

    // 화면상에서도 보이지 않도록 아래쪽 행 숨기기 처리
    for (let r = totalGeneratedRows + 1; r <= wsDaily.rowCount; r++) {
      const row = wsDaily.getRow(r);
      row.hidden = true;
    }

    // 4. 시트 2(산출서) 색칠하기
    const wsCalcColor = wb.getWorksheet("산출서");
    if (wsCalcColor) {
      const colorHex = getTodayColor();
      
      wsCalcColor.eachRow((row) => {
        const cellA = row.getCell(1); // 공번
        const cellG = row.getCell(7); // 루베 (G열은 7번째)
        
        if (cellA && cellA.value) {
          const holeName = String(cellA.value);
          
          if (drilledHoles.includes(holeName)) {
            cellA.fill = {
              type: 'pattern',
              pattern: 'solid',
              fgColor: { argb: colorHex }
            };
          }
          if (groutedHoles.includes(holeName)) {
            cellG.fill = {
              type: 'pattern',
              pattern: 'solid',
              fgColor: { argb: colorHex }
            };
          }
        }
      });
    }

    // 파일 내보내기 (브라우저 다운로드)
    const outBuffer = await wb.xlsx.writeBuffer();
    const blob = new Blob([outBuffer], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    const finalProjectName = fileData?.projectName || '현장';
    a.download = `${finalProjectName} 작업일보.xlsx`;
    document.body.appendChild(a);
    a.click();
    setTimeout(() => {
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
    }, 0);
    
  } catch (error) {
    throw error;
  }
};
