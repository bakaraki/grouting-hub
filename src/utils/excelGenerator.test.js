import test from 'node:test';
import assert from 'node:assert/strict';

import { getQuantityRowFormulas, QUANTITY_SUMMARY_ROWS } from './excelGenerator.js';

test('루베 수식은 m당 루베 값이 기록되는 셀을 참조한다', () => {
  assert.equal(QUANTITY_SUMMARY_ROWS.unitVolume, 4);
  assert.deepEqual(getQuantityRowFormulas(2), {
    totalDepth: 'SUM(C2:F2)',
    cementBags: 'I2*200/40',
    totalVolume: 'G2*$L$4',
  });
});
