import fs from 'fs';
import { generateDailyReport } from './src/utils/excelGenerator.js';
const buffer = fs.readFileSync('결과물 일보 양식 샘플.xlsx');
const fileData = { buffer, projectName: 'Test', startHole: '1', fileName: 'test.xlsx', rows: 100, raw: [[], [], [], ['1','1','1','1','1'], ['2','2','2','2','2']] };
generateDailyReport({ fileData, drillCount: 0, groutCount: 0, holeNumbers: [], flowSheet: 'ASG' }).then(() => console.log('success')).catch(e => { console.log('ERROR:', e.message); console.log(e.stack); });
