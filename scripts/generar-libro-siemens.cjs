// Genera un Libro de Salarios de Siemens: una hoja por empleado a partir de la
// plantilla "LIBRO SALARIOS - Siemens V2.xlsx", con B12 = "APELLIDOS NOMBRES".
// Uso: node scripts/generar-libro-siemens.cjs
const JSZip = require('jszip');
const XLSX = require('xlsx');
const fs = require('fs');
const path = require('path');

const ROOT = path.join(__dirname, '..');
const PLANTILLA = path.join(ROOT, 'public', 'LIBRO SALARIOS - Siemens V2.xlsx');
const DATOS = path.join(ROOT, 'public', 'Datos_Siemens_Enero.xlsx');
const SALIDA = path.join(ROOT, 'LIBRO SALARIOS - Siemens - ENERO 2026.xlsx');

function xmlEscape(s) {
  return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;').replace(/'/g, '&apos;');
}

function limpiarNombreHoja(name) {
  return String(name)
    .replace(/[\[\]:*?/\\]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

(async () => {
  // 1. Empleados desde el Excel de datos
  const wbD = XLSX.readFile(DATOS);
  const rows = XLSX.utils.sheet_to_json(wbD.Sheets[wbD.SheetNames[0]]);
  const empleados = [];
  const usados = new Set();
  for (const r of rows) {
    const apellido = String(r['Legal Surname '] ?? '').trim();
    const nombre = String(r['Employee Legal First Name'] ?? '').trim();
    const full = limpiarNombreHoja((apellido + ' ' + nombre).trim());
    if (!full) { console.log('OMITIDO (sin nombre):', JSON.stringify(r).slice(0, 80)); continue; }
    let hoja = full;
    let n = 2;
    while (usados.has(hoja.toUpperCase())) { hoja = limpiarNombreHoja(full + ' (' + n + ')'); n++; }
    usados.add(hoja.toUpperCase());
    empleados.push(hoja);
  }
  console.log('Empleados:', empleados.length);

  // 2. Abrir libro plantilla
  const zip = await JSZip.loadAsync(fs.readFileSync(PLANTILLA));
  const tplXml = await zip.file('xl/worksheets/sheet1.xml').async('string');
  const tplRels = await zip.file('xl/worksheets/_rels/sheet1.xml.rels').async('string');

  // 3. Reemplazar B12 (shared string -> inline string, preservando estilo s="44")
  const reB12 = /<c\b([^>]*?\br="B12"[^>]*?)(?:\/>|>[\s\S]*?<\/c>)/;
  const mB12 = tplXml.match(reB12);
  if (!mB12) throw new Error('No existe celda B12 en la plantilla');
  const sB12 = (mB12[1].match(/\bs="([^"]+)"/) || [])[1];
  const attrS = sB12 ? ' s="' + sB12 + '"' : '';

  function hojaPara(nombre) {
    return tplXml.replace(reB12,
      '<c r="B12"' + attrS + ' t="inlineStr"><is><t xml:space="preserve">' + xmlEscape(nombre) + '</t></is></c>');
  }

  // 4. Escribir las 60 hojas: la 1ra reutiliza sheet1.xml, el resto sheetN.xml
  const firstNombre = empleados[0];
  const sheetFiles = []; // { path, rid, nombre }
  let nextRid = 100;
  empleados.forEach((nom, i) => {
    const num = i + 1;
    const p = 'xl/worksheets/sheet' + num + '.xml';
    zip.file(p, hojaPara(nom));
    zip.file('xl/worksheets/_rels/sheet' + num + '.xml.rels', tplRels);
    const rid = num === 1 ? 'rId1' : 'rId' + (nextRid++);
    sheetFiles.push({ path: 'worksheets/sheet' + num + '.xml', rid, nombre: nom });
  });

  // 5. Reconstruir <sheets> en workbook.xml
  let wbXml = await zip.file('xl/workbook.xml').async('string');
  const newSheets = sheetFiles.map((s, i) => {
    const name = xmlEscape((i + 1) + '. ' + s.nombre).slice(0, 31);
    return '<sheet name="' + name + '" sheetId="' + (i + 1) + '" r:id="' + s.rid + '"/>';
  }).join('');
  wbXml = wbXml.replace(/<sheets>[\s\S]*?<\/sheets>/, '<sheets>' + newSheets + '</sheets>');

  // 6. Actualizar definedNames: Print_Area localSheetId=0 apunta al nombre de la 1ra hoja
  wbXml = wbXml.replace(
    /<definedName name="_xlnm\.Print_Area" localSheetId="0">[^<]*<\/definedName>/,
    '<definedName name="_xlnm.Print_Area" localSheetId="0">\'' +
      xmlEscape((1 + '. ' + firstNombre).slice(0, 31)) + '\'!$A$1:$Y$42</definedName>'
  );

  // 7. calcPr con fullCalcOnLoad
  wbXml = wbXml.replace(/<calcPr calcId="(\d+)"\s*\/>/, '<calcPr calcId="$1" fullCalcOnLoad="1"/>');
  zip.file('xl/workbook.xml', wbXml);

  // 8. Agregar relaciones de las hojas nuevas en workbook.xml.rels
  let rels = await zip.file('xl/_rels/workbook.xml.rels').async('string');
  const newRels = sheetFiles.slice(1)
    .map(s => '<Relationship Id="' + s.rid + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="' + s.path + '"/>')
    .join('');
  rels = rels.replace('</Relationships>', newRels + '</Relationships>');
  zip.file('xl/_rels/workbook.xml.rels', rels);

  // 9. Content Types: override por cada hoja nueva; quitar calcChain
  let ct = await zip.file('[Content_Types].xml').async('string');
  const newOverrides = sheetFiles.slice(1)
    .map(s => '<Override PartName="/xl/' + s.path + '" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>')
    .join('');
  ct = ct.replace('</Types>', newOverrides + '</Types>');
  ct = ct.replace(/<Override PartName="\/xl\/calcChain\.xml"[^>]*\/>/, '');
  zip.file('[Content_Types].xml', ct);

  // 10. Quitar calcChain (hace referencia a celdas/hojas viejas)
  zip.remove('xl/calcChain.xml');

  // 11. Generar
  const buf = await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
  fs.writeFileSync(SALIDA, buf);
  console.log('Escrito:', SALIDA, '(' + buf.length + ' bytes)');
  console.log('Primeras hojas:', sheetFiles.slice(0, 3).map((s, i) => (i + 1) + '. ' + s.nombre).join(' | '));
  console.log('Ultima hoja:', sheetFiles.length + '. ' + sheetFiles[sheetFiles.length - 1].nombre);
})();
