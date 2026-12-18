import { useState, useRef } from 'react'
import './App.css'
import { procesarNomina, CLIENTES } from './procesarNomina'

function App() {
  const [isHelpExpanded, setIsHelpExpanded] = useState(false)
  const [empresa, setEmpresa] = useState('')
  const [fecha, setFecha] = useState('')
  const [archivoExcel, setArchivoExcel] = useState(null)
  const [dragActive, setDragActive] = useState(false)
  const [archivoLibro, setArchivoLibro] = useState(null)
  const [dragActiveLibro, setDragActiveLibro] = useState(false)
  const [procesando, setProcesando] = useState(false)
  const [resultado, setResultado] = useState(null)
  const [errorMsg, setErrorMsg] = useState(null)
  const fileInputRef = useRef(null)
  const libroInputRef = useRef(null)

  const handleDrag = (e) => {
    e.preventDefault()
    e.stopPropagation()
    if (e.type === 'dragenter' || e.type === 'dragover') setDragActive(true)
    else if (e.type === 'dragleave') setDragActive(false)
  }

  const handleDrop = (e) => {
    e.preventDefault()
    e.stopPropagation()
    setDragActive(false)
    const file = e.dataTransfer.files?.[0]
    if (file) setArchivoExcel(file)
  }

  const handleFileChange = (e) => {
    const file = e.target.files?.[0]
    if (file) setArchivoExcel(file)
  }

  const handleDragLibro = (e) => {
    e.preventDefault()
    e.stopPropagation()
    if (e.type === 'dragenter' || e.type === 'dragover') setDragActiveLibro(true)
    else if (e.type === 'dragleave') setDragActiveLibro(false)
  }

  const handleDropLibro = (e) => {
    e.preventDefault()
    e.stopPropagation()
    setDragActiveLibro(false)
    const file = e.dataTransfer.files?.[0]
    if (file) setArchivoLibro(file)
  }

  const handleLibroChange = (e) => {
    const file = e.target.files?.[0]
    if (file) setArchivoLibro(file)
  }

  const formatBytes = (bytes) => {
    if (bytes < 1024) return bytes + ' B'
    if (bytes < 1024 * 1024) return (bytes / 1024).toFixed(1) + ' KB'
    return (bytes / (1024 * 1024)).toFixed(1) + ' MB'
  }

  const handleGenerar = async () => {
    if (!empresa || !fecha || !archivoExcel || !archivoLibro) return
    setProcesando(true)
    setResultado(null)
    setErrorMsg(null)
    try {
      const { buffer, encontrados, noEncontrados, sinFila, nuevosEmpleados, nombreArchivo } = await procesarNomina(archivoExcel, fecha, archivoLibro, empresa)

      const [y, m] = fecha.split('-')
      const meses = ['Ene','Feb','Mar','Abr','May','Jun','Jul','Ago','Sep','Oct','Nov','Dic']
      const nombreBase = nombreArchivo(meses[parseInt(m, 10) - 1], y)

      // Descargar Excel
      const xlsxBlob = new Blob([buffer], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      })
      const xlsxUrl = URL.createObjectURL(xlsxBlob)
      const xlsxLink = document.createElement('a')
      xlsxLink.href = xlsxUrl
      xlsxLink.download = `${nombreBase}.xlsx`
      xlsxLink.click()
      URL.revokeObjectURL(xlsxUrl)

      setResultado({ encontrados, noEncontrados, sinFila, nuevosEmpleados })
    } catch (err) {
      setErrorMsg(err.message || 'Ocurrió un error al procesar el archivo.')
    } finally {
      setProcesando(false)
    }
  }

  return (
    <div className="app">
      {/* Header Corporativo Solutions & Payroll */}
      <header className="header">
        <div className="container">
          <div className="header-content">
            <div className="logo-container">
              <div className="logo">
                <img 
                  src="/Logo syp.png" 
                  alt="Solutions & Payroll Logo" 
                  width="60" 
                  height="60"
                />
              </div>
              <div className="header-text">
                <h1>Solutions & Payroll</h1>
                <p className="subtitle">Salarios Guatemala - Nómina</p>
              </div>
            </div>
            <div className="welcome-box">
              <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                <path d="M20 21v-2a4 4 0 0 0-4-4H8a4 4 0 0 0-4 4v2"/>
                <circle cx="12" cy="7" r="4"/>
              </svg>
              <span>Bienvenido, Usuario</span>
            </div>
          </div>
        </div>
      </header>

      {/* Contenido Principal */}
      <main className="main-content">
        <div className="container">
          
          {/* Sección de ayuda colapsable (opcional - puedes eliminarla si no la necesitas) */}
          <div className="help-section">
            <button 
              className="help-toggle"
              onClick={() => setIsHelpExpanded(!isHelpExpanded)}
              aria-expanded={isHelpExpanded}
            >
              <div className="help-toggle-header">
                <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                  <circle cx="12" cy="12" r="10"/>
                  <line x1="12" y1="16" x2="12" y2="12"/>
                  <line x1="12" y1="8" x2="12.01" y2="8"/>
                </svg>
                <span>¿Cómo usar esta aplicación?</span>
              </div>
              <svg 
                className={`chevron ${isHelpExpanded ? 'expanded' : ''}`}
                width="20" 
                height="20" 
                viewBox="0 0 24 24" 
                fill="none" 
                stroke="currentColor" 
                strokeWidth="2"
              >
                <polyline points="6 9 12 15 18 9"/>
              </svg>
            </button>
            <div className={`help-content ${isHelpExpanded ? 'expanded' : ''}`}>
              <ol className="help-list">
                <li>
                  <span className="step-number">1</span>
                  <div>
                    <strong>Selecciona la empresa</strong>
                    <p>Elige el cliente (Brands Guatemala, Siemens) para usar su mapeo de columnas.</p>
                  </div>
                </li>
                <li>
                  <span className="step-number">2</span>
                  <div>
                    <strong>Selecciona el mes</strong>
                    <p>Elige el mes y año de la nómina que deseas procesar.</p>
                  </div>
                </li>
                <li>
                  <span className="step-number">3</span>
                  <div>
                    <strong>Sube el archivo de datos</strong>
                    <p>Arrastra o selecciona el Excel de nómina exportado del sistema.</p>
                  </div>
                </li>
                <li>
                  <span className="step-number">4</span>
                  <div>
                    <strong>Sube el Libro de Salarios</strong>
                    <p>Sube el archivo LIBRO SALARIOS acumulado del cliente (el que descargaste del mes anterior).</p>
                  </div>
                </li>
                <li>
                  <span className="step-number">5</span>
                  <div>
                    <strong>Genera el archivo</strong>
                    <p>Presiona "Generar archivo" y se descargará el LIBRO SALARIOS actualizado con los datos del mes.</p>
                  </div>
                </li>
              </ol>
            </div>
          </div>

          {/* Card Principal - Aquí va tu contenido específico */}
          <div className="card">
            <div className="card-header">
              <h2>Generar Libro de Salarios</h2>
              <p className="description">
                Selecciona el mes y sube el archivo de datos para poblar automáticamente el Libro de Salarios Guatemala.
              </p>
            </div>

            <div className="card-body">
              <div className="form-section">
                
                {/* Campo de empresa */}
                <div className="form-group">
                  <label className="label">
                    <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                      <path d="M3 21h18"/>
                      <path d="M5 21V7l7-4 7 4v14"/>
                      <path d="M9 21v-4h6v4"/>
                    </svg>
                    Empresa / Cliente
                  </label>
                  <select
                    value={empresa}
                    onChange={(e) => { setEmpresa(e.target.value); setResultado(null); setErrorMsg(null) }}
                    className="select-input"
                  >
                    <option value="" disabled>Selecciona una empresa...</option>
                    {Object.entries(CLIENTES).map(([id, cfg]) => (
                      <option key={id} value={id}>{cfg.label}</option>
                    ))}
                  </select>
                </div>

                {/* Campo de mes */}
                <div className="form-group">
                  <label className="label">
                    <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                      <rect x="3" y="4" width="18" height="18" rx="2" ry="2"/>
                      <line x1="16" y1="2" x2="16" y2="6"/>
                      <line x1="8" y1="2" x2="8" y2="6"/>
                      <line x1="3" y1="10" x2="21" y2="10"/>
                    </svg>
                    Mes a procesar
                  </label>
                  <input
                    type="month"
                    value={fecha}
                    onChange={(e) => { setFecha(e.target.value); setResultado(null); setErrorMsg(null) }}
                    className="select-input"
                  />
                </div>

                {/* Subida de libro de datos mensual */}
                <div className="form-group">
                  <label className="label">
                    <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                      <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/>
                      <polyline points="14 2 14 8 20 8"/>
                      <line x1="16" y1="13" x2="8" y2="13"/>
                      <line x1="16" y1="17" x2="8" y2="17"/>
                      <polyline points="10 9 9 9 8 9"/>
                    </svg>
                    Libro de datos mensual
                  </label>
                  <input
                    ref={fileInputRef}
                    type="file"
                    accept=".xlsx,.xls"
                    className="file-input"
                    onChange={handleFileChange}
                  />
                  <div
                    className={`drop-zone ${dragActive ? 'drag-active' : ''} ${archivoExcel ? 'has-file' : ''}`}
                    onClick={() => fileInputRef.current?.click()}
                    onDragEnter={handleDrag}
                    onDragOver={handleDrag}
                    onDragLeave={handleDrag}
                    onDrop={handleDrop}
                  >
                    {archivoExcel ? (
                      <div className="file-preview">
                        <div className="file-icon">
                          <svg width="32" height="32" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                            <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/>
                            <polyline points="14 2 14 8 20 8"/>
                          </svg>
                        </div>
                        <div className="file-details">
                          <p className="file-name">{archivoExcel.name}</p>
                          <p className="file-size">{formatBytes(archivoExcel.size)}</p>
                        </div>
                        <button
                          className="btn-remove"
                          onClick={(e) => { e.stopPropagation(); setArchivoExcel(null); setResultado(null); setErrorMsg(null); fileInputRef.current.value = '' }}
                          title="Quitar archivo"
                        >
                          <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                            <line x1="18" y1="6" x2="6" y2="18"/>
                            <line x1="6" y1="6" x2="18" y2="18"/>
                          </svg>
                        </button>
                      </div>
                    ) : (
                      <div className="drop-zone-content">
                        <svg width="48" height="48" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.5">
                          <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/>
                          <polyline points="17 8 12 3 7 8"/>
                          <line x1="12" y1="3" x2="12" y2="15"/>
                        </svg>
                        <div className="drop-zone-text">
                          <p className="drop-zone-title">Arrastra el libro de datos mensual aquí</p>
                          <p className="drop-zone-subtitle">o haz clic para seleccionarlo</p>
                        </div>
                        <p className="drop-zone-hint">.xlsx, .xls</p>
                      </div>
                    )}
                  </div>
                </div>

                {/* Subida de Libro de Salarios */}
                <div className="form-group">
                  <label className="label">
                    <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                      <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/>
                      <polyline points="14 2 14 8 20 8"/>
                      <line x1="12" y1="11" x2="12" y2="17"/>
                      <line x1="9" y1="14" x2="15" y2="14"/>
                    </svg>
                    Libro de Salarios (.xlsx)
                  </label>
                  <input
                    ref={libroInputRef}
                    type="file"
                    accept=".xlsx,.xls"
                    className="file-input"
                    onChange={handleLibroChange}
                  />
                  <div
                    className={`drop-zone ${dragActiveLibro ? 'drag-active' : ''} ${archivoLibro ? 'has-file' : ''}`}
                    onClick={() => libroInputRef.current?.click()}
                    onDragEnter={handleDragLibro}
                    onDragOver={handleDragLibro}
                    onDragLeave={handleDragLibro}
                    onDrop={handleDropLibro}
                  >
                    {archivoLibro ? (
                      <div className="file-preview">
                        <div className="file-icon">
                          <svg width="32" height="32" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                            <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/>
                            <polyline points="14 2 14 8 20 8"/>
                          </svg>
                        </div>
                        <div className="file-details">
                          <p className="file-name">{archivoLibro.name}</p>
                          <p className="file-size">{formatBytes(archivoLibro.size)}</p>
                        </div>
                        <button
                          className="btn-remove"
                          onClick={(e) => { e.stopPropagation(); setArchivoLibro(null); setResultado(null); setErrorMsg(null); libroInputRef.current.value = '' }}
                          title="Quitar archivo"
                        >
                          <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                            <line x1="18" y1="6" x2="6" y2="18"/>
                            <line x1="6" y1="6" x2="18" y2="18"/>
                          </svg>
                        </button>
                      </div>
                    ) : (
                      <div className="drop-zone-content">
                        <svg width="48" height="48" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.5">
                          <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/>
                          <polyline points="17 8 12 3 7 8"/>
                          <line x1="12" y1="3" x2="12" y2="15"/>
                        </svg>
                        <div className="drop-zone-text">
                          <p className="drop-zone-title">Arrastra el Libro de Salarios aquí</p>
                          <p className="drop-zone-subtitle">o haz clic para seleccionarlo</p>
                        </div>
                        <p className="drop-zone-hint">.xlsx, .xls</p>
                      </div>
                    )}
                  </div>
                </div>

                {/* Botón de acción */}
                <button
                  className="btn-primary"
                  disabled={!empresa || !fecha || !archivoExcel || !archivoLibro || procesando}
                  onClick={handleGenerar}
                >
                  {procesando ? (
                    <>
                      <svg className="spinner" width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                        <path d="M21 12a9 9 0 1 1-6.219-8.56"/>
                      </svg>
                      Procesando...
                    </>
                  ) : (
                    <>
                      <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                        <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/>
                        <polyline points="7 10 12 15 17 10"/>
                        <line x1="12" y1="15" x2="12" y2="3"/>
                      </svg>
                      Generar archivo
                    </>
                  )}
                </button>

                {/* Mensaje de error */}
                {errorMsg && (
                  <div className="result-section result-error">
                    <div className="result-title result-title--error">
                      <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                        <circle cx="12" cy="12" r="10"/>
                        <line x1="15" y1="9" x2="9" y2="15"/>
                        <line x1="9" y1="9" x2="15" y2="15"/>
                      </svg>
                      Error al procesar
                    </div>
                    <p className="result-msg">{errorMsg}</p>
                  </div>
                )}

                {/* Panel de resultados */}
                {resultado && (
                  <div className="result-section result-success">
                    <div className="result-title result-title--success">
                      <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                        <path d="M22 11.08V12a10 10 0 1 1-5.93-9.14"/>
                        <polyline points="22 4 12 14.01 9 11.01"/>
                      </svg>
                      Archivo generado y descargado
                    </div>

                    <div className="result-stats">
                      <span className="result-badge result-badge--ok">{resultado.encontrados.length} procesados</span>
                      {resultado.nuevosEmpleados.length > 0 && (
                        <span className="result-badge result-badge--new">{resultado.nuevosEmpleados.length} hoja(s) nueva(s)</span>
                      )}
                      {resultado.noEncontrados.length > 0 && (
                        <span className="result-badge result-badge--warn">{resultado.noEncontrados.length} no encontrados</span>
                      )}
                      {resultado.sinFila.length > 0 && (
                        <span className="result-badge result-badge--warn">{resultado.sinFila.length} sin fila de mes</span>
                      )}
                    </div>

                    {resultado.nuevosEmpleados.length > 0 && (
                      <div className="result-group">
                        <p className="result-group-title">Hojas nuevas creadas (empleados nuevos):</p>
                        <ul className="result-list">
                          {resultado.nuevosEmpleados.map((n) => (
                            <li key={n} className="result-item result-item--new">{n}</li>
                          ))}
                        </ul>
                      </div>
                    )}

                    {resultado.noEncontrados.length > 0 && (
                      <div className="result-group">
                        <p className="result-group-title">Empleados no encontrados en el libro:</p>
                        <ul className="result-list">
                          {resultado.noEncontrados.map((n) => (
                            <li key={n} className="result-item result-item--warn">{n}</li>
                          ))}
                        </ul>
                      </div>
                    )}

                    {resultado.sinFila.length > 0 && (
                      <div className="result-group">
                        <p className="result-group-title">Sin fila para el mes seleccionado:</p>
                        <ul className="result-list">
                          {resultado.sinFila.map((n) => (
                            <li key={n} className="result-item result-item--warn">{n}</li>
                          ))}
                        </ul>
                      </div>
                    )}
                  </div>
                )}

              </div>
            </div>
          </div>
        </div>
      </main>

      {/* Footer */}
      <footer className="footer">
        <div className="container">
          <p>&copy; {new Date().getFullYear()} Solutions & Payroll. Todos los derechos reservados.</p>
        </div>
      </footer>
    </div>
  )
}

export default App
