const XLSX = require('xlsx');
const wb = XLSX.readFile('public/LIBRO SALARIOS.xlsx', { cellDates: true });
const ws = wb.Sheets['1. Victor Oswaldo Duarte'];
const range = XLSX.utils.decode_range(ws['!ref']);
for (let r = 0; r <= Math.min(39, range.e.r); r++) {
  const cells = [];
  for (let c = range.s.c; c <= range.e.c; c++) {
    const addr = XLSX.utils.encode_cell({ r, c });
    const cell = ws[addr];
    if (cell && cell.v !== undefined && cell.v !== '') {
      cells.push(`${XLSX.utils.encode_col(c)}:${JSON.stringify(cell.v)}`);
    }
  }
  if (cells.length) console.log(`Row ${r+1}: ${cells.join(' | ')}`);
}
