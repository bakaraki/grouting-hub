import XLSX from 'xlsx';
import fs from 'fs';
import path from 'path';

const readExcel = (filename) => {
  const filePath = path.resolve('..', filename);
  const wb = XLSX.readFile(filePath);
  
  const result = {};
  
  for (const sheetName of wb.SheetNames) {
    const ws = wb.Sheets[sheetName];
    const data = XLSX.utils.sheet_to_json(ws, { header: 1 });
    result[sheetName] = data.filter(row => row.length > 0).slice(0, 30);
  }
  
  fs.writeFileSync(`${filename}.json`, JSON.stringify(result, null, 2));
  console.log(`Saved ${filename}.json with sheets: ${wb.SheetNames.join(', ')}`);
};

readExcel('원본 산출서 샘플.xlsx');
readExcel('결과물 일보 양식 샘플.xlsx');
