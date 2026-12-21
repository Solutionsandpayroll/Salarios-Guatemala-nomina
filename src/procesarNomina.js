import * as XLSX from 'xlsx'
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

// --- Client configurations ---
//
// celdas: lista de destinos en el libro.
//   { col, headers: [...] }        -> 1 header: escribe solo si hay valor numerico.
//                                     Varios headers: escribe la SUMA siempre (0 si no hay).
//                                     Con onlyIfPresent: si NINGUN header existe en el
//                                     archivo de datos, no escribe nada (celda intacta).
//   { col, computed: fn(emp) }     -> valor calculado, se escribe siempre.
// nombreEmpleado: fn(emp) -> string con el nombre para casar contra el nombre de hoja.

export const CLIENTES = {
  brands: {
    label: 'Brands Guatemala',
    nombreArchivo: (mes, anio) => `LIBRO SALARIOS - ${mes} ${anio}`,
    nombreEmpleado: (emp) => emp['Nombre completo de la empleada  (Employee Full Name)'],
    celdas: [
      { col: 'D', headers: ['Salario Nominal'] },
      { col: 'E', headers: ['Días a pagar (Payable Days)'] },
      { col: 'H', headers: ['010 Salario (Basic Salary)'] },
      { col: 'K', headers: ['150 Vacaciones en Planilla (Holidays in Payroll)'] },
      { col: 'L', headers: ['120 Comisiones (Commissions)'] },
      { col: 'N', headers: ['540 IGSS'] },
      { col: 'O', headers: ['550 ISR'] },
      { col: 'P', headers: [
        'Prestamo Interno de SPB  (SPB Internal Loan)',
        '570 Seguro Médico (Medical Insurance)',
        '510 Boleto de Ornato (Ornament Ticket)',
      ] },
      { col: 'R', headers: ['070 Car Allowance (Car Allowance)'] },
      { col: 'T', headers: ['050 Bonificación Decreto (Decree Bonus)'] },
      { col: 'W', headers: ['Total Neto'] },
    ],
  },
  siemens: {
    label: 'Siemens',
    nombreArchivo: (mes, anio) => `LIBRO SALARIOS - Siemens - ${mes} ${anio}`,
    nombreEmpleado: (emp) => {
      const apellido = String(emp['Legal Surname '] ?? '').trim()
      const nombre = String(emp['Employee Legal First Name'] ?? '').trim()
      return (apellido + ' ' + nombre).trim()
    },
    celdas: [
      { col: 'D', headers: ['Base Salary (Salario Base)'] },
      { col: 'E', headers: ['Days Worked'] },
      { col: 'H', headers: ['Base Salary (Salario Base)'] },
      { col: 'I', headers: [
        'Extra Hours 50% (Horas Extra) 50% (Current Month)',
        'Extra Hours (Holiday) 200% (Current Month)',
      ] },
      { col: 'K', headers: ['Vacations Day (Vacaciones)_Current'] },
      // "Commissions (Comisiones)" y "Comisiones from June" son duplicadas (mismo valor);
      // el Total Earning las incluye una sola vez -> tomar max, nunca suma.
      { col: 'L', computed: (emp) => Math.max(
        Number(emp['Commissions (Comisiones)']) || 0,
        Number(emp['Comisiones from June']) || 0
      ) },
      { col: 'N', headers: ['Employee Contribution Social Security (Deducción IGSS)'] },
      { col: 'O', headers: ['Income Tax (Impuesto sobre la Renta)'] },
      { col: 'P', computed: (emp) => {
        const num = (v) => { const n = Number(v); return isNaN(n) ? 0 : n }
        return num(emp['Total Deduction'])
          - num(emp['Employee Contribution Social Security (Deducción IGSS)'])
          - num(emp['Income Tax (Impuesto sobre la Renta)'])
      } },
      { col: 'R', headers: [
        'Housing Allowance',
        'Other Variable Payments',
        'Transportation Allowances / Support',
      ] },
      // Bono 14 / Bono Aguinaldo: solo aparecen en algunos meses; si no existen, S queda intacta
      { col: 'S', headers: ['Bono 14', 'Bono Aguinaldo'], onlyIfPresent: true },
      { col: 'T', headers: ['Incentive Bonus'] },
      { col: 'W', headers: ['Net Pay'] },
    ],
  },
}

function num(v) {
  if (v === undefined || v === null || v === '') return NaN
  const n = Number(v)
  return isNaN(n) ? NaN : n
}

// --- Main function ---

/**
 * @param {File}   archivoExcel  Monthly data file uploaded by user
 * @param {string} mesAnio       "YYYY-MM" from the month input
 * @param {File}   archivoLibro  LIBRO SALARIOS file uploaded by user
 * @param {string} clienteId     key of CLIENTES ('brands' | 'siemens')
 */
export async function procesarNomina(archivoExcel, mesAnio, archivoLibro, clienteId = 'brands') {
  const cfg = CLIENTES[clienteId]
  if (!cfg) throw new Error('Cliente no configurado: ' + clienteId)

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
    const nombreCompleto = cfg.nombreEmpleado(emp)
    if (!nombreCompleto) continue

    const sheetName = encontrarHoja(String(nombreCompleto).trim(), sheetNames)
    if (!sheetName) { noEncontrados.push(nombreCompleto); continue }

    const sheetPath = nameToPath[sheetName]
    if (!sheetPath || !zip.file(sheetPath)) { noEncontrados.push(nombreCompleto); continue }

    // Read sheet XML, do surgical cell replacements directly in the string
    let xml = await zip.file(sheetPath).async('string')

    // Write each mapped column value
    for (const celda of cfg.celdas) {
      if (celda.computed) {
        const v = num(celda.computed(emp))
        xml = setCellValue(xml, celda.col + row, isNaN(v) ? 0 : v)
      } else if (celda.headers.length === 1) {
        const v = num(emp[celda.headers[0]])
        if (!isNaN(v)) xml = setCellValue(xml, celda.col + row, v)
      } else {
        const presentes = celda.headers.filter((h) => emp[h] !== undefined)
        if (!presentes.length && celda.onlyIfPresent) continue
        const suma = presentes.reduce((acc, h) => {
          const v = num(emp[h])
          return acc + (isNaN(v) ? 0 : v)
        }, 0)
        xml = setCellValue(xml, celda.col + row, suma)
      }
    }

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

  return { buffer, encontrados, noEncontrados, sinFila: [], nuevosEmpleados: [], nombreArchivo: cfg.nombreArchivo }
}
