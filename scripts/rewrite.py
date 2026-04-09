import sys, os

out_path = os.path.join(os.path.dirname(__file__), '..', 'src', 'procesarNomina.js')
out_path = os.path.normpath(out_path)

content = r"""import * as XLSX from 'xlsx'
import JSZip from 'jszip'

// --- Name normalization helpers ---

function normalizar(str) {
  if (!str) return ''
  return String(str).normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().trim()
}

function scoreCoincidencia(nombreHoja, nombreCompleto) {
  const cleanHoja = normalizar(nombreHoja.replace(/^\d+\.\s*/, ''))
  const cleanFull = normalizar(nombreCompleto)
  const wordsHoja = cleanHoja.split(/\s+/).filter((w) => w.length >= 3)
  const wordsFull = cleanFull.split(/\s+/)
  if (!wordsHoja.length) return 0
  let hits = 0
  for (const wh of wordsHoja) {
    if (wordsFull.some((wf) => wf === wh || wf.startsWith(wh) || wh.startsWith(wf))) hits++
  }
  return hits / wordsHoja.length
}

function encontrarHoja(nombreCompleto, sheetNames) {
  let best = null, bestScore = 0
  for (const name of sheetNames) {
    const s = scoreCoincidencia(name, nombreCompleto)
    if (s > bestScore) { bestScore = s; best = name }
  }
  return bestScore >= 0.6 ? best : null
}

// --- Cell writing helpers (pure string, no DOM, no XMLSerializer) ---
//
// A cell element in sheet XML looks like one of:
//   <c r="D21" s="5"/>
//   <c r="D21" s="5"><v>100</v></c>
//   <c r="D21" s="5"><f>SUM(H21:L21)</f><v>0</v></c>
//
// Strategy: match the whole <c> element by its r= attribute,
// preserve the style attribute "s", replace everything else.

function _buildCellRegex(cellRef) {
  // cellRef is always like "D21" - no regex special chars needed
  return new RegExp('<c\\b([^>]*?\\br="' + cellRef + '"[^>]*?)(?:\\/>|>[\\s\\S]*?<\\/c>)')
}

function _extractStyle(attrs) {
  const m = attrs.match(/\bs="([^"]+)"/)
  return m ? ' s="' + m[1] + '"' : ''
}

function setCellValue(sheetXml, cellRef, value) {
  const re = _buildCellRegex(cellRef)
  const m = sheetXml.match(re)
  if (!m) return sheetXml
  const sAttr = _extractStyle(m[1])
  return sheetXml.replace(re, '<c r="' + cellRef + '"' + sAttr + '><v>' + value + '</v></c>')
}

function setCellFormula(sheetXml, cellRef, formula) {
  const re = _buildCellRegex(cellRef)
  const m = sheetXml.match(re)
  if (!m) return sheetXml
  const sAttr = _extractStyle(m[1])
  return sheetXml.replace(re, '<c r="' + cellRef + '"' + sAttr + '><f>' + formula + '</f><v>0</v></c>')
}

// --- Column mapping ---

const MAPEO = [
  ['Salario Nominal', 'D'],
  ['D\u00edas a pagar (Payable Days)', 'E'],
  ['010 Salario (Basic Salary)', 'H'],
  ['150 Vacaciones en Planilla (Holidays in Payroll)', 'K'],
  ['120 Comisiones (Commissions)', 'L'],
  ['540 IGSS', 'N'],
  ['550 ISR', 'O'],
  ['070 Car Allowance (Car Allowance)', 'R'],
  ['050 Bonificaci\u00f3n Decreto (Decree Bonus)', 'T'],
  ['Total Neto', 'W'],
]

// Column P = sum of these three source fields
const COLS_P = [
  'Prestamo Interno de SPB  (SPB Internal Loan)',
  '570 Seguro M\u00e9dico (Medical Insurance)',
  '510 Boleto de Ornato (Ornament Ticket)',
]

// --- Main function ---

/**
 * @param {File}   archivoExcel  Monthly data file uploaded by user
 * @param {string} mesAnio       "YYYY-MM" from the month input
 * @param {File}   archivoLibro  LIBRO SALARIOS file uploaded by user
 */
export async function procesarNomina(archivoExcel, mesAnio, archivoLibro) {
  const [, monthStr] = mesAnio.split('-')
  const month = parseInt(monthStr, 10) // 1-12
  const row = 20 + month               // row 21=Jan, row 22=Feb, ..., row 32=Dec

  // 1. Load LIBRO SALARIOS as ZIP
  if (!archivoLibro) throw new Error('Debes subir el archivo Libro de Salarios.')
  const zip = await JSZip.loadAsync(await archivoLibro.arrayBuffer())

  // 2. Parse workbook.xml with regex (read-only - no write-back)
  const wbXml = await zip.file('xl/workbook.xml').async('string')
  const sheetNames = []
  const nameToRid = {}
  for (const m of wbXml.matchAll(/<sheet\b([^>]+?)(?:\/>|>)/g)) {
    const attrs = m[1]
    const nameM = attrs.match(/\bname="([^"]*)"/)
    const ridM  = attrs.match(/\br:id="([^"]*)"/)
    if (nameM && ridM) {
      sheetNames.push(nameM[1])
      nameToRid[nameM[1]] = ridM[1]
    }
  }

  // 3. Parse workbook.xml.rels with regex to get rId -> file path
  const relsXml = await zip.file('xl/_rels/workbook.xml.rels').async('string')
  const ridToPath = {}
  for (const m of relsXml.matchAll(/<Relationship\b([^>]+?)(?:\/>|>)/g)) {
    const attrs  = m[1]
    const idM     = attrs.match(/\bId="([^"]*)"/)
    const targetM = attrs.match(/\bTarget="([^"]*)"/)
    if (idM && targetM) ridToPath[idM[1]] = targetM[1]
  }

  // Build name -> full ZIP path (e.g. "xl/worksheets/sheet1.xml")
  const nameToPath = {}
  for (const [name, rid] of Object.entries(nameToRid)) {
    const target = ridToPath[rid]
    if (target) nameToPath[name] = target.startsWith('xl/') ? target : 'xl/' + target
  }

  // 4. Read employee data with SheetJS (read-only)
  const uploadBuf = await archivoExcel.arrayBuffer()
  const wbDatos   = XLSX.read(new Uint8Array(uploadBuf), { type: 'array' })
  const wsDatos   = wbDatos.Sheets[wbDatos.SheetNames[0]]
  const empleados = XLSX.utils.sheet_to_json(wsDatos)

  const encontrados   = []
  const noEncontrados = []

  // 5. Process each employee
  for (const emp of empleados) {
    const nombreCompleto = emp['Nombre completo de la empleada  (Employee Full Name)']
    if (!nombreCompleto) continue

    const sheetName = encontrarHoja(String(nombreCompleto).trim(), sheetNames)
    if (!sheetName) { noEncontrados.push(nombreCompleto); continue }

    const sheetPath = nameToPath[sheetName]
    if (!sheetPath || !zip.file(sheetPath)) { noEncontrados.push(nombreCompleto); continue }

    // Read sheet XML, do surgical cell replacements directly in the string
    let xml = await zip.file(sheetPath).async('string')

    // Write each mapped column value
    for (const [header, col] of MAPEO) {
      const val = emp[header]
      if (val !== undefined && val !== null && val !== '') {
        const num = Number(val)
        if (!isNaN(num)) xml = setCellValue(xml, col + row, num)
      }
    }

    // Column P = sum of three discount fields
    const valP = COLS_P.reduce((acc, h) => {
      const v = Number(emp[h])
      return acc + (isNaN(v) ? 0 : v)
    }, 0)
    xml = setCellValue(xml, 'P' + row, valP)

    // Formulas M and Q (Excel will recalculate on open)
    xml = setCellFormula(xml, 'M' + row, 'SUM(H' + row + ':L' + row + ')')
    xml = setCellFormula(xml, 'Q' + row, 'SUM(N' + row + ':P' + row + ')')

    zip.file(sheetPath, xml)
    encontrados.push(nombreCompleto)
  }

  // 6. Remove cached calculation chain so Excel recalculates everything
  zip.remove('xl/calcChain.xml')

  // 7. Ensure Excel recalculates formulas on open
  let wbXmlFinal = await zip.file('xl/workbook.xml').async('string')
  if (!/<calcPr\b[^>]*fullCalcOnLoad/.test(wbXmlFinal)) {
    if (/<calcPr\b/.test(wbXmlFinal)) {
      wbXmlFinal = wbXmlFinal
        .replace(/<calcPr([^>]*?)\/>/, function(_, a) { return '<calcPr' + a + ' fullCalcOnLoad="1"/>' })
        .replace(/<calcPr([^>]*[^/])>/, function(_, a) { return '<calcPr' + a + ' fullCalcOnLoad="1">' })
    } else {
      wbXmlFinal = wbXmlFinal.replace('</workbook>', '<calcPr fullCalcOnLoad="1"/></workbook>')
    }
    zip.file('xl/workbook.xml', wbXmlFinal)
  }

  // 8. Generate output ZIP buffer
  const buffer = await zip.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' })

  return { buffer, encontrados, noEncontrados, sinFila: [], nuevosEmpleados: [] }
}
"""

with open(out_path, 'w', encoding='utf-8') as f:
    f.write(content)

print('Written:', out_path)
print('Length:', len(content))
