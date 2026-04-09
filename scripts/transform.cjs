/**
 * Transformation script: replaces DOM-based XML sheet helpers with
 * string-based equivalents (no XMLSerializer) and updates all call sites.
 */
const fs = require('fs');
const path = require('path');
const filePath = path.join(__dirname, '..', 'src', 'procesarNomina.js');

let src = fs.readFileSync(filePath, 'utf8');
const originalLength = src.length;

// ─────────────────────────────────────────────────────────────────────────────
// CHANGE 1: Replace getOrCreateCell / setCellNumber / setCellFormula
//           with string-based helpers that avoid XMLSerializer
// ─────────────────────────────────────────────────────────────────────────────

const newHelpers = `
/** Extrae el string <row r="N" ...>...</row> del XML de la hoja. */
function extractRowStr(sheetXml, rowNum) {
  const re = new RegExp('<row\\\\b[^>]*\\\\br="' + rowNum + '"[^>]*>[\\\\s\\\\S]*?<\\/row>');
  const m = sheetXml.match(re);
  return m ? m[0] : null;
}

/** Reemplaza el <row r="N"> en el XML de la hoja por newRowStr. */
function replaceRowStr(sheetXml, rowNum, newRowStr) {
  const re = new RegExp('<row\\\\b[^>]*\\\\br="' + rowNum + '"[^>]*>[\\\\s\\\\S]*?<\\/row>');
  return sheetXml.replace(re, function() { return newRowStr; });
}

function _clearCellContent(content) {
  return content
    .replace(/<f[^>]*\\/>/g, '')
    .replace(/<f[^>]*>[\\s\\S]*?<\\/f>/g, '')
    .replace(/<v>[\\s\\S]*?<\\/v>/g, '');
}

/** Escribe un valor numerico en una celda dentro de un string de fila XML. */
function setCellNumberStr(rowStr, cellRef, value) {
  const colPart = cellRef.match(/^([A-Z]+)/)[1];
  const re = new RegExp('<c\\\\b([^>]*\\\\br="' + cellRef + '"[^>]*)>([\\\\s\\\\S]*?)<\\/c>');
  if (re.test(rowStr)) {
    return rowStr.replace(re, function(_, attrs, content) {
      const cleanAttrs = attrs.replace(/\\s+t=["'][^"']*["']/g, '');
      const cleanContent = _clearCellContent(content);
      return '<c' + cleanAttrs + '>' + cleanContent + '<v>' + value + '<\\/v><\\/c>';
    });
  }
  const colNum = colLetterToNum(colPart);
  const newCell = '<c r="' + cellRef + '"><v>' + value + '<\\/v><\\/c>';
  let inserted = false;
  let result = rowStr.replace(/<c\b[^>]*\br="([A-Z]+)\d+"[^>]*>[\s\S]*?<\/c>/g, function(match, col) {
    if (!inserted && colLetterToNum(col) > colNum) { inserted = true; return newCell + match; }
    return match;
  });
  return inserted ? result : result.replace('<\\/row>', newCell + '<\\/row>');
}

/** Escribe una formula en una celda dentro de un string de fila XML. */
function setCellFormulaStr(rowStr, cellRef, formula) {
  const colPart = cellRef.match(/^([A-Z]+)/)[1];
  const re = new RegExp('<c\\\\b([^>]*\\\\br="' + cellRef + '"[^>]*)>([\\\\s\\\\S]*?)<\\/c>');
  if (re.test(rowStr)) {
    return rowStr.replace(re, function(_, attrs, content) {
      const cleanAttrs = attrs.replace(/\\s+t=["'][^"']*["']/g, '');
      const cleanContent = _clearCellContent(content);
      return '<c' + cleanAttrs + '>' + cleanContent + '<f>' + formula + '<\\/f><v>0<\\/v><\\/c>';
    });
  }
  const colNum = colLetterToNum(colPart);
  const newCell = '<c r="' + cellRef + '"><f>' + formula + '<\\/f><v>0<\\/v><\\/c>';
  let inserted = false;
  let result = rowStr.replace(/<c\b[^>]*\br="([A-Z]+)\d+"[^>]*>[\s\S]*?<\/c>/g, function(match, col) {
    if (!inserted && colLetterToNum(col) > colNum) { inserted = true; return newCell + match; }
    return match;
  });
  return inserted ? result : result.replace('<\\/row>', newCell + '<\\/row>');
}

/** Limpia valores y formulas en columnas D-W de una fila XML string. */
function clearDataCellsStr(rowStr) {
  const colD = colLetterToNum('D'), colW = colLetterToNum('W');
  return rowStr.replace(/<c\b([^>]*\br="([A-Z]+)\d+"[^>]*)>([\s\S]*?)<\/c>/g, function(match, attrs, col, content) {
    const colN = colLetterToNum(col);
    if (colN >= colD && colN <= colW) {
      return '<c' + attrs + '>' + _clearCellContent(content) + '<\\/c>';
    }
    return match;
  });
}
`;

// Find the boundary: from JSDoc before getOrCreateCell through end of setCellFormula
const domStart = src.indexOf('function getOrCreateCell(rowEl, cellRef) {');
if (domStart === -1) { console.error('ERROR: getOrCreateCell not found'); process.exit(1); }

// Find the JSDoc comment before it
const jsdocMarker = '/**';
let jsdocPos = src.lastIndexOf(jsdocMarker, domStart);
// Only use it if it's immediately before the function (max 300 chars back)
const actualStart = (jsdocPos !== -1 && domStart - jsdocPos < 300) ? jsdocPos : domStart;

// End marker: setCellFormula ends with `  vEl.textContent = '0'\n}`
const setCellFormulaEnd = src.indexOf("function setCellFormula(");
if (setCellFormulaEnd === -1) { console.error('ERROR: setCellFormula not found'); process.exit(1); }
// Find the closing } of setCellFormula
let braceCount = 0;
let funcEnd = -1;
for (let i = setCellFormulaEnd; i < src.length; i++) {
  if (src[i] === '{') braceCount++;
  else if (src[i] === '}') {
    braceCount--;
    if (braceCount === 0) { funcEnd = i + 1; break; }
  }
}
if (funcEnd === -1) { console.error('ERROR: setCellFormula end brace not found'); process.exit(1); }

src = src.slice(0, actualStart) + newHelpers + '\n' + src.slice(funcEnd);
console.log('Change 1 done. New length:', src.length, '(was', originalLength + ')');

// ─────────────────────────────────────────────────────────────────────────────
// CHANGE 2: New employee sheet – replace DOM clearing + XMLSerializer
// ─────────────────────────────────────────────────────────────────────────────

// 2a: Replace   `const newSheetDoc = ...`  through the nested for-loops
const domParseMarker = '      const newSheetDoc = new DOMParser().parseFromString(lastXml, \'application/xml\')';
const domParseIdx = src.indexOf(domParseMarker);
if (domParseIdx === -1) { console.error('ERROR: newSheetDoc not found'); process.exit(1); }

// Find the end of the for-loop block (look for the double-closing brace pattern `      }`)
// The block ends after the two nested for loops – look for the 3rd `      }` at proper indent
let blockEnd = domParseIdx + domParseMarker.length;
let depth = 0;
let inBlock = false;
for (let i = blockEnd; i < src.length; i++) {
  if (src[i] === '{') { depth++; inBlock = true; }
  else if (src[i] === '}') {
    depth--;
    if (inBlock && depth === 0) {
      blockEnd = i + 1;
      break;
    }
  }
}

const newClearingCode = `
      // 2. Limpiar valores de datos en filas 21-32 (columnas D-W) via string
      let newSheetXml = lastXml;
      for (let rn = 21; rn <= 32; rn++) {
        const rowStr = extractRowStr(newSheetXml, rn);
        if (rowStr) newSheetXml = replaceRowStr(newSheetXml, rn, clearDataCellsStr(rowStr));
      }`;

src = src.slice(0, domParseIdx) + newClearingCode + src.slice(blockEnd);
console.log('Change 2a done. New length:', src.length);

// 2b: Replace XMLSerializer save for new sheet
const xmlSerNewSheet = 'new XMLSerializer().serializeToString(newSheetDoc)';
const idx2b = src.indexOf(xmlSerNewSheet);
if (idx2b === -1) { console.error('ERROR: XMLSerializer for newSheetDoc not found'); process.exit(1); }
src = src.slice(0, idx2b) + 'newSheetXml' + src.slice(idx2b + xmlSerNewSheet.length);
console.log('Change 2b done. New length:', src.length);

// ─────────────────────────────────────────────────────────────────────────────
// CHANGE 3: Main employee processing – replace DOM cell writes + XMLSerializer
// ─────────────────────────────────────────────────────────────────────────────

// 3a: Find `encontrados.push(nombreCompleto)` followed by the cell-write block
//     Replace from after it through XMLSerializer save
const cellWriteStart = src.indexOf("if (!isNaN(num)) setCellNumber(targetRowEl,");
if (cellWriteStart === -1) { console.error('ERROR: setCellNumber call not found'); process.exit(1); }

// Find the line start (go back to newline)
let lineStart = cellWriteStart;
while (lineStart > 0 && src[lineStart - 1] !== '\n') lineStart--;

// Walk back to find `encontrados.push(nombreCompleto)` line before this section
const encontradosPush = src.lastIndexOf('    encontrados.push(nombreCompleto)', cellWriteStart);
if (encontradosPush === -1) { console.error('ERROR: encontrados.push not found'); process.exit(1); }
const afterEncontradosPush = src.indexOf('\n', encontradosPush) + 1;

// Find end: `zip.file(sheetPath, new XMLSerializer().serializeToString(sheetDoc))`
const xmlSerMainSheet = "zip.file(sheetPath, new XMLSerializer().serializeToString(sheetDoc))";
const xmlSerMainIdx = src.indexOf(xmlSerMainSheet, cellWriteStart);
if (xmlSerMainIdx === -1) { console.error('ERROR: XMLSerializer for sheetDoc not found'); process.exit(1); }
const afterXmlSerMain = src.indexOf('\n', xmlSerMainIdx) + 1;

const newCellWriteCode = `
    // Get row as string, modify cells without XMLSerializer
    let rowStr = extractRowStr(sheetXml, targetRowNum);
    if (!rowStr) { sinFila.push(\`\${nombreCompleto} (hoja: "\${sheetName}")\`); continue; }

    encontrados.push(nombreCompleto);

    // ── 7. Escribir valores en las celdas del mes ──
    for (const [header, col] of MAPEO) {
      const val = emp[header];
      if (val !== undefined && val !== null && val !== '') {
        const num = Number(val);
        if (!isNaN(num)) rowStr = setCellNumberStr(rowStr, \`\${col}\${targetRowNum}\`, num);
      }
    }

    // Columna P = suma de los tres campos de descuentos adicionales
    const valP = COLS_P.reduce((acc, h) => {
      const v = Number(emp[h]);
      return acc + (isNaN(v) ? 0 : v);
    }, 0);
    rowStr = setCellNumberStr(rowStr, \`P\${targetRowNum}\`, valP);

    // ── 8. Formulas: M = SUM(H:L),  Q = SUM(N:P) ──
    rowStr = setCellFormulaStr(rowStr, \`M\${targetRowNum}\`, \`SUM(H\${targetRowNum}:L\${targetRowNum})\`);
    rowStr = setCellFormulaStr(rowStr, \`Q\${targetRowNum}\`, \`SUM(N\${targetRowNum}:P\${targetRowNum})\`);

    // ── 9. Guardar la hoja modificada directamente (sin XMLSerializer) ──
    zip.file(sheetPath, replaceRowStr(sheetXml, targetRowNum, rowStr));
`;

// Remove the old `encontrados.push` + everything through the XMLSerializer line
// Replace from `encontrados.push(nombreCompleto)\n` through the XMLSerializer line
src = src.slice(0, encontradosPush) + newCellWriteCode + src.slice(afterXmlSerMain);
console.log('Change 3 done. New length:', src.length);

fs.writeFileSync(filePath, src, 'utf8');
console.log('All done. File saved.');
