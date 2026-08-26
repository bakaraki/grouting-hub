import test from 'node:test';
import assert from 'node:assert/strict';
import ExcelJS from 'exceljs';

import { parseHQData } from './calcParser.js';

test('병합된 지층 헤더에서 심도/공 열을 읽고 총심도 열은 무시한다', async () => {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet('전개도 테스트');

  sheet.mergeCells('B3:F4');
  sheet.getCell('B3').value = '.no';
  sheet.mergeCells('J3:L4');
  sheet.getCell('J3').value = '공수';

  const layers = [
    { name: '토사층', start: 'M', depthEnd: 'N', totalStart: 'O', totalEnd: 'P', depth: 10.5, total: 21 },
    { name: '풍화암', start: 'Q', depthEnd: 'R', totalStart: 'S', totalEnd: 'T', depth: 5, total: 10 },
    { name: '연암', start: 'U', depthEnd: 'V', totalStart: 'W', totalEnd: 'X', depth: 1, total: 2 },
    { name: '경암', start: 'Y', depthEnd: 'Z', totalStart: 'AA', totalEnd: 'AB', depth: 0.5, total: 1 },
  ];

  for (const layer of layers) {
    sheet.mergeCells(`${layer.start}3:${layer.totalEnd}3`);
    sheet.getCell(`${layer.start}3`).value = layer.name;
    sheet.mergeCells(`${layer.start}4:${layer.depthEnd}4`);
    sheet.getCell(`${layer.start}4`).value = '심도/공';
    sheet.mergeCells(`${layer.totalStart}4:${layer.totalEnd}4`);
    sheet.getCell(`${layer.totalStart}4`).value = '총심도';
    sheet.getCell(`${layer.start}5`).value = layer.depth;
    sheet.getCell(`${layer.totalStart}5`).value = layer.total;
  }

  sheet.getCell('B5').value = 1;
  sheet.getCell('E5').value = 2;
  sheet.getCell('J5').value = 2;

  const { holeList } = await parseHQData(workbook);

  assert.equal(holeList.length, 2);
  assert.deepEqual(holeList[0], {
    holeId: '1',
    interval: '1~2',
    soilDepth: 10.5,
    weatheredRockDepth: 5,
    softRockDepth: 1,
    hardRockDepth: 0.5,
    rockDepth: 6.5,
  });
  assert.deepEqual(holeList[1], { ...holeList[0], holeId: '2' });
});
