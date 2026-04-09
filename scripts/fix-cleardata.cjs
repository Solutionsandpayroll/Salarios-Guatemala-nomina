/**
 * Fix clearDataCellsStr: replaces the entire function with the correct version.
 */
const fs = require('fs');
const path = require('path');
const filePath = path.join(__dirname, '..', 'src', 'procesarNomina.js');

let src = fs.readFileSync(filePath, 'utf8');

// Find and replace the entire clearDataCellsStr function
const funcName = 'function clearDataCellsStr(rowStr) {';
const start = src.indexOf(funcName);
if (start === -1) { console.error('clearDataCellsStr not found'); process.exit(1); }

// Find closing brace
let depth = 0;
let end = -1;
for (let i = start; i < src.length; i++) {
  if (src[i] === '{') depth++;
  else if (src[i] === '}') {
    depth--;
    if (depth === 0) { end = i + 1; break; }
  }
}
if (end === -1) { console.error('closing brace not found'); process.exit(1); }

const correctFunc = `function clearDataCellsStr(rowStr) {
  const colD = colLetterToNum('D'), colW = colLetterToNum('W');
  return rowStr.replace(/<c\\b([^>]*\\br="([A-Z]+)\\d+"[^>]*)>([\\s\\S]*?)<\\/c>/g, function(match, attrs, col, content) {
    const colN = colLetterToNum(col);
    if (colN >= colD && colN <= colW) {
      return '<c' + attrs + '>' + _clearCellContent(content) + '</c>';
    }
    return match;
  });
}`;

// Also fix the JSDoc comment before it if there's a broken one
// Find if there's a /** comment right before the function
let jsdocStart = src.lastIndexOf('/**', start);
const replaceStart = (jsdocStart !== -1 && start - jsdocStart < 200) ? jsdocStart : start;

src = src.slice(0, replaceStart) + correctFunc + src.slice(end);

// Verify
if (src.includes('[sS]*?')) {
  console.error('WARNING: [sS]*? still found!');
} else {
  console.log('SUCCESS: all [sS]*? patterns fixed.');
}

fs.writeFileSync(filePath, src, 'utf8');
console.log('clearDataCellsStr fixed. Done.');
