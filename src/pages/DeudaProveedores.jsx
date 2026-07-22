import { useState, useMemo } from 'react'
import * as XLSX from 'xlsx'
import { Link } from 'react-router-dom'
import { fmtARS, parseExcelDate } from '../utils'

const COLORS = ['#e34948','#eb6834','#eda100','#3987e5','#1baf7a','#4a3aa7','#e87ba4','#008300']
const PAGE = 20

function tipoGroup(t) {
  const s = (t || '').toLowerCase()
  if (s.includes('factura'))                                    return 'Factura'
  if (s.includes('comprobante'))                               return 'Comprobante interno'
  if (s.includes('crédito') || s.includes('credito'))         return 'Nota de crédito'
  if (s.includes('débito') || s.includes('debito'))           return 'Nota de débito'
  return 'Otro'
}

function TipoBadge({ tipo }) {
  const s = (tipo || '').toLowerCase()
  if (s.includes('factura'))                                  return <span className="badge badge-factura">{tipo}</span>
  if (s.includes('comprobante'))                              return <span className="badge badge-interno">{tipo}</span>
  if (s.includes('crédito') || s.includes('credito'))        return <span className="badge badge-nc">{tipo}</span>
  if (s.includes('débito') || s.includes('debito'))          return <span className="badge badge-nd">{tipo}</span>
  return <span className="badge badge-otro">{tipo}</span>
}

function DeudaPill({ v }) {
  if (!v || v <= 0)  return <span className="deuda-cero">—</span>
  if (v >= 1000000)  return <span className="deuda-pill deuda-alta">{fmtARS(v)}</span>
  if (v >= 100000)   return <span className="deuda-pill deuda-media">{fmtARS(v)}</span>
  return <span className="deuda-pill deuda-baja">{fmtARS(v)}</span>
}

function normalize(r) {
  const k = {}
  Object.keys(r).forEach(key => { k[key.trim().toLowerCase().replace(/\s+/g, '_')] = r[key] })
  return k
}

export default function DeudaProveedores() {
  const [resumenRows, setResumenRows] = useState([])
  const [compRows, setCompRows]       = useState([])
  const [fileName, setFileName]       = useState('')
  const [activeTab, setActiveTab]     = useState('resumen')
  const [dragOver, setDragOver]       = useState(false)
  const [fileError, setFileError]     = useState(null)

  const [sortR, setSortR] = useState('deuda');  const [dirR, setDirR] = useState(-1); const [pageR, setPageR] = useState(1)
  const [sortC, setSortC] = useState('deuda');  const [dirC, setDirC] = useState(-1); const [pageC, setPageC] = useState(1)
  const [filterProveedor, setFilterProveedor]         = useState('')
  const [filterTipo, setFilterTipo]                   = useState('')
  const [filterCompProveedor, setFilterCompProveedor] = useState('')

  function isValidFile(wb, raw1) {
    if (wb.SheetNames.length < 2) return false
    if (!raw1.length) return false
    const keys = Object.keys(raw1[0]).map(k => k.toLowerCase().replace(/\s+/g, '_'))
    return keys.some(k => k.includes('proveedor')) && keys.some(k => k.includes('deuda'))
  }

  function parseFile(file) {
    setFileError(null)
    const reader = new FileReader()
    reader.onload = e => {
      const wb = XLSX.read(e.target.result, { type: 'array' })

      const ws1  = wb.Sheets[wb.SheetNames[0]]
      const raw1 = XLSX.utils.sheet_to_json(ws1)
      if (!isValidFile(wb, raw1)) {
        setFileError('Este archivo no corresponde al informe de deuda con proveedores. Verificá que estés cargando el archivo correcto.')
        return
      }

      const rRows = raw1.map(r => {
        const n = normalize(r)
        return { proveedor: String(n.proveedor || ''), deuda: Math.abs(parseFloat(n.deuda) || 0) }
      }).filter(r => r.proveedor)

      const ws2  = wb.Sheets[wb.SheetNames[1]]
      const raw2 = XLSX.utils.sheet_to_json(ws2)
      const cRows = raw2.map(r => {
        const n = normalize(r)
        return {
          proveedor: String(n.proveedor || ''),
          cuit:      String(n.cuit || ''),
          fecha:     parseExcelDate(n['fecha_facturación'] || n.fecha_facturacion || n['fecha_de_facturacion'] || n.fecha_facturaci__n || ''),
          tipo:      String(n['tipo_comprobante'] || n.tipo || ''),
          nro:       String(n['número_factura'] || n['numero_factura'] || n['número de factura'] || n.n_mero_factura || ''),
          pventa:    String(n['punto_venta'] || ''),
          monto:     parseFloat(n['monto_total'] || 0) || 0,
          deuda:     parseFloat(n.deuda || 0) || 0,
        }
      }).filter(r => r.proveedor)

      const fechaMatch = file.name.match(/\d{2}-\d{2}-\d{4}/)
      const fecha = fechaMatch ? fechaMatch[0] : ''
      setFileName(`${file.name}${fecha ? ' · Hasta ' + fecha : ''} · ${rRows.length} proveedores · ${cRows.length} comprobantes`)
      setResumenRows(rRows)
      setCompRows(cRows)
      setSortR('deuda'); setDirR(-1); setPageR(1)
      setSortC('deuda'); setDirC(-1); setPageC(1)
      setFilterProveedor(''); setFilterTipo(''); setFilterCompProveedor('')
      setActiveTab('resumen')
    }
    reader.readAsArrayBuffer(file)
  }

  const kpis = useMemo(() => {
    if (!resumenRows.length) return []
    const conDeuda     = resumenRows.filter(r => r.deuda > 0)
    const totalDeuda   = conDeuda.reduce((s, r) => s + r.deuda, 0)
    const top          = [...conDeuda].sort((a, b) => b.deuda - a.deuda)[0]
    const compConDeuda = compRows.filter(r => r.deuda > 0)
    const tiposUnicos  = [...new Set(compConDeuda.map(r => tipoGroup(r.tipo)))].length
    return [
      { label: 'Deuda total con proveedores',       value: fmtARS(totalDeuda), cls: 'danger',  sub: `${conDeuda.length} proveedores con deuda` },
      { label: 'Proveedor al que más se le debe',   value: top ? top.proveedor.split(' ').slice(0, 2).join(' ') : '—', cls: 'warning', sub: top ? fmtARS(top.deuda) : '' },
      { label: 'Comprobantes adeudados',            value: compConDeuda.length, cls: 'neutral', sub: 'con deuda pendiente > 0' },
      { label: 'Tipos de comprobante',              value: tiposUnicos,         cls: 'neutral', sub: 'en deuda pendiente' },
    ]
  }, [resumenRows, compRows])

  const barsData = useMemo(() => {
    return [...resumenRows].filter(r => r.deuda > 0).sort((a, b) => b.deuda - a.deuda).slice(0, 8)
  }, [resumenRows])

  const tiposData = useMemo(() => {
    const map = {}
    compRows.filter(r => r.deuda > 0).forEach(r => {
      const g = tipoGroup(r.tipo)
      if (!map[g]) map[g] = { count: 0, total: 0 }
      map[g].count++; map[g].total += r.deuda
    })
    return Object.entries(map).sort((a, b) => b[1].total - a[1].total)
  }, [compRows])

  const filteredResumen = useMemo(() => {
    const q = filterProveedor.toLowerCase()
    return resumenRows.filter(r => r.deuda > 0 && (!q || r.proveedor.toLowerCase().includes(q)))
  }, [resumenRows, filterProveedor])

  const sortedResumen = useMemo(() => {
    return [...filteredResumen].sort((a, b) => {
      const va = a[sortR], vb = b[sortR]
      return (typeof va === 'number' ? va - vb : String(va).localeCompare(String(vb))) * dirR
    })
  }, [filteredResumen, sortR, dirR])

  const pagesR    = Math.ceil(sortedResumen.length / PAGE) || 1
  const safePageR = Math.min(pageR, pagesR)
  const slicedR   = sortedResumen.slice((safePageR - 1) * PAGE, safePageR * PAGE)
  const totalDeudaR = filteredResumen.reduce((s, r) => s + r.deuda, 0)

  const filteredComp = useMemo(() => {
    const q = filterCompProveedor.toLowerCase()
    return compRows.filter(r =>
      r.deuda > 0 &&
      (!filterTipo || r.tipo.includes(filterTipo)) &&
      (!q || r.proveedor.toLowerCase().includes(q))
    )
  }, [compRows, filterTipo, filterCompProveedor])

  const sortedComp = useMemo(() => {
    return [...filteredComp].sort((a, b) => {
      const va = a[sortC], vb = b[sortC]
      return (typeof va === 'number' ? va - vb : String(va).localeCompare(String(vb))) * dirC
    })
  }, [filteredComp, sortC, dirC])

  const pagesC    = Math.ceil(sortedComp.length / PAGE) || 1
  const safePageC = Math.min(pageC, pagesC)
  const slicedC   = sortedComp.slice((safePageC - 1) * PAGE, safePageC * PAGE)
  const totalMontoC = filteredComp.reduce((s, r) => s + r.monto, 0)
  const totalDeudaC = filteredComp.reduce((s, r) => s + r.deuda, 0)

  function handleSortR(col) { if (sortR === col) setDirR(d => -d); else { setSortR(col); setDirR(-1) }; setPageR(1) }
  function handleSortC(col) { if (sortC === col) setDirC(d => -d); else { setSortC(col); setDirC(-1) }; setPageC(1) }

  const SortIconR = ({ col }) => <span className="sort-icon">{sortR === col ? (dirR === 1 ? '↑' : '↓') : '↕'}</span>
  const SortIconC = ({ col }) => <span className="sort-icon">{sortC === col ? (dirC === 1 ? '↑' : '↓') : '↕'}</span>

  if (!resumenRows.length) {
    return (
      <div className="page">
        <div className="screen-upload">
          <Link to="/" className="back-link">← Volver al inicio</Link>
          <span className="upload-logo">Boxer · Informes</span>
          <h1 className="upload-heading">Deuda con proveedores</h1>
          <p className="upload-sub">Cargá el Excel exportado desde Boxer para visualizar el estado de deuda pendiente con proveedores</p>
          <p className="upload-boxer-path">
            Descargá el archivo desde: Informes › Informes parciales › Compras y proveedores › Deuda con proveedores
          </p>
          <div
            className={`upload-zone${dragOver ? ' drag-over' : ''}`}
            onDragOver={e => { e.preventDefault(); setDragOver(true) }}
            onDragLeave={() => setDragOver(false)}
            onDrop={e => { e.preventDefault(); setDragOver(false); if (e.dataTransfer.files[0]) parseFile(e.dataTransfer.files[0]) }}
          >
            <i className="ti ti-file-spreadsheet"></i>
            <p>Arrastrá el archivo aquí</p>
            <label className="upload-btn" htmlFor="file-input">
              <i className="ti ti-upload" style={{ fontSize: '13px', marginRight: '4px' }}></i> Buscar archivo
            </label>
          </div>
          <input type="file" id="file-input" accept=".xlsx,.xls" style={{ display: 'none' }}
            onChange={e => e.target.files[0] && parseFile(e.target.files[0])} />
          {fileError && (
            <div className="upload-error">
              <i className="ti ti-alert-circle"></i>
              <p>{fileError}</p>
            </div>
          )}
        </div>
      </div>
    )
  }

  return (
    <div className="page">
      <div className="dash-header">
        <div className="dash-header-left">
          <Link to="/" className="back-link" style={{ marginBottom: '4px' }}>← Volver al inicio</Link>
          <p className="dash-title">Deuda con proveedores</p>
          <p className="dash-sub">{fileName}</p>
        </div>
        <button className="btn-reload" onClick={() => { setResumenRows([]); setCompRows([]); setFileName('') }}>
          <i className="ti ti-upload" style={{ fontSize: '13px' }}></i> Cargar otro archivo
        </button>
      </div>

      <div className="kpi-row">
        {kpis.map(k => (
          <div className="kpi" key={k.label}>
            <p className="kpi-label">{k.label}</p>
            <p className={`kpi-value ${k.cls}`}>{k.value}</p>
            <p className="kpi-sub">{k.sub}</p>
          </div>
        ))}
      </div>

      <div className="tabs">
        {['resumen', 'comprobantes'].map(tab => (
          <button key={tab} className={`tab-btn${activeTab === tab ? ' active' : ''}`} onClick={() => setActiveTab(tab)}>
            {tab === 'resumen' ? 'Resumen por proveedor' : 'Comprobantes adeudados'}
          </button>
        ))}
      </div>

      {activeTab === 'resumen' && (
        <>
          <div className="panel-row">
            <div className="panel">
              <p className="panel-title">Mayores deudas por proveedor</p>
              {barsData.length === 0
                ? <p style={{ color: 'var(--text-muted)', fontSize: '13px' }}>Sin deuda pendiente</p>
                : barsData.map((r, i) => {
                    const max = barsData[0]?.deuda || 1
                    const pct = Math.round(r.deuda / max * 100)
                    const label = r.proveedor.length > 18 ? r.proveedor.slice(0, 18) + '…' : r.proveedor
                    return (
                      <div className="bar-row" key={r.proveedor}>
                        <span className="bar-name" title={r.proveedor}>{label}</span>
                        <div className="bar-track">
                          <div className="bar-fill" style={{ width: `${pct}%`, background: COLORS[i % COLORS.length] }}>{fmtARS(r.deuda)}</div>
                        </div>
                      </div>
                    )
                  })
              }
            </div>
            <div className="panel">
              <p className="panel-title">Distribución por tipo de comprobante</p>
              {tiposData.length === 0
                ? <p style={{ color: 'var(--text-muted)', fontSize: '13px' }}>Sin datos</p>
                : tiposData.map(([tipo, d], i) => (
                    <div className="tipo-row" key={tipo}>
                      <span className="tipo-dot" style={{ background: COLORS[i % COLORS.length] }}></span>
                      <span className="tipo-label">{tipo}</span>
                      <span className="tipo-count">{d.count} comp.</span>
                      <span className="tipo-val">{fmtARS(d.total)}</span>
                    </div>
                  ))
              }
            </div>
          </div>

          <div className="panel">
            <p className="panel-title">Todos los proveedores con deuda</p>
            <div className="filter-bar">
              <span className="filter-label">Buscar</span>
              <input type="text" value={filterProveedor} placeholder="Nombre del proveedor…" style={{ width: '220px' }}
                onChange={e => { setFilterProveedor(e.target.value); setPageR(1) }} />
            </div>
            <div className="table-wrap">
              <table>
                <thead>
                  <tr>
                    <th className={sortR === 'proveedor' ? 'active' : ''} onClick={() => handleSortR('proveedor')}>Proveedor <SortIconR col="proveedor" /></th>
                    <th className={`num${sortR === 'deuda' ? ' active' : ''}`} onClick={() => handleSortR('deuda')}>Deuda pendiente <SortIconR col="deuda" /></th>
                  </tr>
                </thead>
                <tbody>
                  {slicedR.map((r, i) => (
                    <tr key={i}>
                      <td>{r.proveedor}</td>
                      <td className="num"><DeudaPill v={r.deuda} /></td>
                    </tr>
                  ))}
                </tbody>
                <tfoot>
                  <tr>
                    <td>Total ({sortedResumen.length} proveedores)</td>
                    <td className="num">{fmtARS(totalDeudaR)}</td>
                  </tr>
                </tfoot>
              </table>
            </div>
            <div className="pagination">
              <span>Página {safePageR} de {pagesR}</span>
              <button disabled={safePageR === 1} onClick={() => setPageR(p => p - 1)}>‹ Anterior</button>
              <button disabled={safePageR === pagesR} onClick={() => setPageR(p => p + 1)}>Siguiente ›</button>
            </div>
          </div>
        </>
      )}

      {activeTab === 'comprobantes' && (
        <div className="panel">
          <p className="panel-title">Comprobantes con deuda pendiente</p>
          <div className="filter-bar">
            <span className="filter-label">Tipo</span>
            <select value={filterTipo} onChange={e => { setFilterTipo(e.target.value); setPageC(1) }}>
              <option value="">Todos</option>
              <option value="Factura">Facturas</option>
              <option value="Comprobante interno">Comp. internos</option>
              <option value="Notas de Crédito">Notas de crédito</option>
              <option value="Notas de Débito">Notas de débito</option>
            </select>
            <span className="filter-label">Buscar proveedor</span>
            <input type="text" value={filterCompProveedor} placeholder="Nombre…" style={{ width: '180px' }}
              onChange={e => { setFilterCompProveedor(e.target.value); setPageC(1) }} />
          </div>
          <div className="table-wrap">
            <table>
              <thead>
                <tr>
                  <th className={sortC === 'proveedor' ? 'active' : ''} onClick={() => handleSortC('proveedor')}>Proveedor <SortIconC col="proveedor" /></th>
                  <th className={sortC === 'fecha' ? 'active' : ''} onClick={() => handleSortC('fecha')}>Fecha fact. <SortIconC col="fecha" /></th>
                  <th className={sortC === 'tipo' ? 'active' : ''} onClick={() => handleSortC('tipo')}>Tipo <SortIconC col="tipo" /></th>
                  <th className={`num${sortC === 'nro' ? ' active' : ''}`} onClick={() => handleSortC('nro')}>Nro. factura <SortIconC col="nro" /></th>
                  <th className={`num${sortC === 'monto' ? ' active' : ''}`} onClick={() => handleSortC('monto')}>Monto total <SortIconC col="monto" /></th>
                  <th className={`num${sortC === 'deuda' ? ' active' : ''}`} onClick={() => handleSortC('deuda')}>Deuda <SortIconC col="deuda" /></th>
                </tr>
              </thead>
              <tbody>
                {slicedC.map((r, i) => (
                  <tr key={i}>
                    <td>{r.proveedor}</td>
                    <td style={{ color: 'var(--text-muted)' }}>{r.fecha}</td>
                    <td><TipoBadge tipo={r.tipo} /></td>
                    <td className="num" style={{ color: 'var(--text-muted)' }}>{r.nro}</td>
                    <td className="num">{fmtARS(r.monto)}</td>
                    <td className="num"><DeudaPill v={r.deuda} /></td>
                  </tr>
                ))}
              </tbody>
              <tfoot>
                <tr>
                  <td colSpan={4}>Total ({sortedComp.length} comprobantes)</td>
                  <td className="num">{fmtARS(totalMontoC)}</td>
                  <td className="num">{fmtARS(totalDeudaC)}</td>
                </tr>
              </tfoot>
            </table>
          </div>
          <div className="pagination">
            <span>Página {safePageC} de {pagesC}</span>
            <button disabled={safePageC === 1} onClick={() => setPageC(p => p - 1)}>‹ Anterior</button>
            <button disabled={safePageC === pagesC} onClick={() => setPageC(p => p + 1)}>Siguiente ›</button>
          </div>
        </div>
      )}
    </div>
  )
}
