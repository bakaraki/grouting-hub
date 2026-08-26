/**
 * 업로드된 원본 산출서(uploadedWb)를 분석하여 다음 데이터를 추출합니다.
 * 1. 토사층 m당 루베수 단가
 * 2. 풍화암 m당 루베수 단가
 * 3. 1번 공부터 N번 공까지의 개별 심도 데이터 리스트
 * @param {ExcelJS.Workbook} wb - exceljs Workbook 객체
 * @returns {Object} { soilUnitVolume, rockUnitVolume, holeList }
 */
export async function parseHQData(wb) {
  let soilUnitVolume = 0;
  let rockUnitVolume = 0;
  let holeList = [];

  // 넘버링 방식은 연번(Sequence) + 구간(Interval) 병기 모드로 단일화됨
  let currentSeq;

  // 단가 단위주입량은 여기서 하드코딩하지 않습니다.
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
            // ExcelJS는 병합된 셀의 값을 병합 범위 전체에 반복해서 돌려준다.
            // 마지막 병합 셀을 선택하면 "심도/공"이 아니라 "총심도" 열을 읽게 되므로
            // 병합 범위의 기준 셀(master)만 헤더 후보로 사용한다.
            if (cell.isMerged && cell.master && cell.master.address !== cell.address) {
              return;
            }

            const val = cell.text || cell.value;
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
