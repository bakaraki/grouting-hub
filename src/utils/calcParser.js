import * as XLSX from 'xlsx-js-style';

/**
 * 업로드된 원본 산출서(uploadedWb)를 분석하여 다음 데이터를 추출합니다.
 * 1. 토사층 m당 루베수 단가
 * 2. 풍화암 m당 루베수 단가
 * 3. 1번 공부터 N번 공까지의 개별 심도 데이터 리스트
 * @param {ExcelJS.Workbook} wb - exceljs Workbook 객체
 * @param {Object} fileData - 사용자가 설정한 초기 현장 데이터 (startHole, numberingType 등)
 * @returns {Object} { soilUnitVolume, rockUnitVolume, holeList }
 */
export async function parseHQData(wb, fileData) {
  let soilUnitVolume = 0;
  let rockUnitVolume = 0;
  let holeList = [];

  let currentHoleNumberStr = fileData?.startHole || '1';
  // 넘버링 방식은 연번(Sequence) + 구간(Interval) 병기 모드로 단일화됨
  let currentSeq = 1;

  // 1. 단가 추출 (JS-CGM산출 시트 등에서)
  let calcSheet = null;
  wb.eachSheet((sheet) => {
    if (sheet.name.includes('JS-CGM산출') || sheet.name.includes('산출')) {
      if (!calcSheet) calcSheet = sheet;
    }
  });

  if (calcSheet) {
    let soilVolume = 0, soilDepth = 0;
    let rockVolume = 0, rockDepth = 0;

    calcSheet.eachRow((row) => {
      let rowValues = row.values || [];
      // 엑셀JS row.values는 1-index 기반 배열이므로 [empty, A, B, C...] 형태
      const rowStr = rowValues.join(' ');
      
      // 토사층 주입량 찾기
      if (rowStr.includes('-토사층 주입량')) {
        // [empty, empty, '-토사층 주입량', empty, empty, 1.987, ... ]
        // 숫자만 추출
        for (let i = 1; i < rowValues.length; i++) {
          if (typeof rowValues[i] === 'number') {
            if (rowValues[i] > 100) { // 986공 같은 큰 숫자 무시
              if (!soilVolume) soilVolume = 0; // 이건 m3가 아닐 확률이 높음
            } else if (rowValues[i] < 10 && rowValues[i] > 0 && !soilVolume) {
              // 1.987 (체적) 찾음 -> 하지만 총 주입량은 뒤쪽의 수식 결과 (예: 560.326)
            }
          }
        }
      }
    });

    // 위에서 구한 1.987 / 7.027 같은 복잡한 파싱보다는,
    // JS-CGM산출 시트의 정확한 좌표값에서 가져오는 것은 현장마다 조금씩 셀이 밀릴 수 있음.
    // 안전하게, 텍스트 검색으로 m당 주입량을 찾아내야 함.
    // 내용이 맞지 않으면 무시
  }

  // 더 이상 단가 단위주입량을 여기서 하드코딩으로 지정하지 않습니다.
  // App.jsx에서 사용자 확인을 거친 전체루베/전체심도를 통해 동적으로 계산됩니다.
  
  // 2. 설계도 시트에서 .no 구간과 심도 파싱
  let blueprintSheet = null;
  wb.eachSheet((sheet) => {
    if (sheet.name.includes('전개도')) {
      blueprintSheet = sheet;
    }
  });

  if (blueprintSheet) {
    let startRow = -1;
    blueprintSheet.eachRow((row, rowNumber) => {
      let rowValues = row.values || [];
      const hasNo = rowValues.some(v => typeof v === 'string' && v.includes('.no'));
      if (hasNo && startRow === -1) {
        startRow = rowNumber + 2; // .no 헤더의 2칸 아래부터 데이터 시작
      }
    });

      if (startRow !== -1) {
        // 시작 공번 상태 초기화
        currentSeq = 1;

        // 지질 주석 컬럼 동적 탐색
        let soilCol = 13;
        let weatheredRockCol = 17;
        let softRockCol = -1;
        let hardRockCol = -1;

        const scanRow = (rowObj) => {
          rowObj.eachCell({ includeEmpty: true }, (cell, colNumber) => {
            const val = cell.value;
            if (val && typeof val === 'string') {
              const cleanVal = val.replace(/\s+/g, '');
              if (cleanVal.includes('토사')) {
                soilCol = colNumber;
              } else if (cleanVal.includes('풍화암')) {
                weatheredRockCol = colNumber;
              } else if (cleanVal.includes('연암')) {
                softRockCol = colNumber;
              } else if (cleanVal.includes('경암')) {
                hardRockCol = colNumber;
              }
            }
          });
        };

        if (startRow > 2) {
          scanRow(blueprintSheet.getRow(startRow - 2));
          scanRow(blueprintSheet.getRow(startRow - 1));
        }

        for (let r = startRow; r <= startRow + 500; r++) { // 넉넉히 500줄 탐색
          const row = blueprintSheet.getRow(r);
          const vals = row.values || [];
          
          let startNo = vals[2];
          let endNo = vals[5];
          let holeCount = vals[10]; 
          let soilDepth = vals[soilCol]; 
          let weatheredRockDepth = vals[weatheredRockCol]; 
          let softRockDepth = softRockCol !== -1 ? vals[softRockCol] : 0;
          let hardRockDepth = hardRockCol !== -1 ? vals[hardRockCol] : 0;

          if (startNo && typeof startNo === 'object') startNo = startNo.result;
          if (endNo && typeof endNo === 'object') endNo = endNo.result;
          if (holeCount && typeof holeCount === 'object') holeCount = holeCount.result;
          if (soilDepth && typeof soilDepth === 'object') soilDepth = soilDepth.result;
          if (weatheredRockDepth && typeof weatheredRockDepth === 'object') weatheredRockDepth = weatheredRockDepth.result;
          if (softRockDepth && typeof softRockDepth === 'object') softRockDepth = softRockDepth.result;
          if (hardRockDepth && typeof hardRockDepth === 'object') hardRockDepth = hardRockDepth.result;

          // 값이 숫자가 아니면(빈줄 등) 중단
          if (typeof holeCount !== 'number' || holeCount <= 0) break;

          const intervalStr = (startNo !== undefined && endNo !== undefined) ? `${startNo}~${endNo}` : '';

          // 공수(holeCount)만큼 리스트 생성
          for (let i = 0; i < holeCount; i++) {
            let holeId = String(currentSeq);
            currentSeq++;

            const sVal = typeof soilDepth === 'number' ? soilDepth : 0;
            const wVal = typeof weatheredRockDepth === 'number' ? weatheredRockDepth : 0;
            const rVal = typeof softRockDepth === 'number' ? softRockDepth : 0;
            const hVal = typeof hardRockDepth === 'number' ? hardRockDepth : 0;

            holeList.push({
              holeId: holeId,
              interval: intervalStr,
              soilDepth: sVal,
              weatheredRockDepth: wVal,
              softRockDepth: rVal,
              hardRockDepth: hVal,
              rockDepth: wVal + rVal + hVal // backward compatibility for total rock depth
            });
          }
        }
      }
  }

  return { soilUnitVolume, rockUnitVolume, holeList };
}
