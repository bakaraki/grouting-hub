import XLSX from 'xlsx-js-style';
import fs from 'fs';
import path from 'path';

const copyPage = (ws, startRow, targetRow, pageRows) => {
  const range = XLSX.utils.decode_range(ws['!ref']);
  
  for (let r = 0; r < pageRows; r++) {
    for (let c = range.s.c; c <= range.e.c; c++) {
      const srcRef = XLSX.utils.encode_cell({ c: c, r: startRow + r });
      const dstRef = XLSX.utils.encode_cell({ c: c, r: targetRow + r });
      
      if (ws[srcRef]) {
        ws[dstRef] = JSON.parse(JSON.stringify(ws[srcRef]));
      }
    }
  }

  if (ws['!rows']) {
    for (let r = 0; r < pageRows; r++) {
      if (ws['!rows'][startRow + r]) {
        ws['!rows'][targetRow + r] = JSON.parse(JSON.stringify(ws['!rows'][startRow + r]));
      }
    }
  }

  if (ws['!merges']) {
    const newMerges = [];
    ws['!merges'].forEach(m => {
      if (m.s.r >= startRow && m.e.r < startRow + pageRows) {
        newMerges.push({
          s: { c: m.s.c, r: m.s.r - startRow + targetRow },
          e: { c: m.e.c, r: m.e.r - startRow + targetRow }
        });
      }
    });
    ws['!merges'].push(...newMerges);
  }

  range.e.r = Math.max(range.e.r, targetRow + pageRows - 1);
  ws['!ref'] = XLSX.utils.encode_range(range);
};

try {
  console.log("Reading template...");
  const filePath = path.resolve('../public/template.xlsx');
  const wb = XLSX.readFile(filePath, { cellStyles: true, cellNF: true });
  const ws = wb.Sheets[wb.SheetNames[0]]; 
  
  const range = XLSX.utils.decode_range(ws['!ref']);
  const maxRow = range.e.r;
  const pageRows = 30;
  
  console.log(`Max row is ${maxRow}`);
  let nextRow = (Math.floor(maxRow / pageRows) + 1) * pageRows;
  
  console.log(`Copying template (0-29) to start at row ${nextRow}`);
  copyPage(ws, 0, nextRow, pageRows);
  
  XLSX.writeFile(wb, 'output_test.xlsx');
  console.log("Success");
} catch(e) {
  console.error(e);
}
