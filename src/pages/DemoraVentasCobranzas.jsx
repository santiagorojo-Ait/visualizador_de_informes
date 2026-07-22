import { useState, useMemo } from 'react'
import * as XLSX from 'xlsx'
import { Link } from 'react-router-dom'
import { fmtARS, parseExcelDate } from '../utils'

const BUCKETS = [
  { label: 'Al día (0 días)',  min: 0,  max: 0,        color: '#1baf7a' },
  { label: '1 a 7 días',      min: 1,  max: 7,        color: '#5ecba1' },
  { label: '8 a 15 días',     min: 8,  max: 15,       color: '#eda100' },
  { label: '16 a 30 días',    min: 16, max: 30,       color: '#eb6834' },
  { label: 'Más de 30 días',  min: 31, max: Infinity, color: '#e34948' },
]

function diasClass(d) {
  if (d === 0) return 'dias-ok'
  if (d <= 7)  return 'dias-low'
  if (d <= 15) return 'dias-mid'
  return 'dias-high'
}

function EstadoBadge({ estado }) {
  if (estado === 'Pagada')  return <span className="badge badge-pagada">Pagada</span>
  if (estado === 'Parcial') return <span className="badge badge-parcial">Parcial</span>
  return <span className="badge badge-impaga">Impaga</span>
}

const PAGE_SIZE = 15

export default function DemoraVentasCobranzas() {
  const [allRows, setAllRows]         = useState([])
  const [fileName, setFileName]       = useState('')
  const [sortCol, setSortCol]         = useState('dias')
  const [sortDir, setSortDir]         = useState(-1)
  const [currentPage, setCurrentPage] = useState(1)
  const [filterEstado, setFilterEstado]   = useState('')
  const [filterDiasMin, setFilterDiasMin] = useState('')
  const [filterCliente, setFilterCliente] = useState('')
  const [dragOver, setDragOver]       = useState(false)
  const [fileError, setFileError]     = useState(null)

  function isValidFile(raw) {
    if (!raw.length) return false
    const keys = Object.keys(raw[0]).map(k => k.toLowerCase().replace(/\s+/g, '_'))
    const hasCliente = keys.some(k => k.includes('cliente'))
    const hasDias    = keys.some(k => k.includes('demora') || k === 'dias')
    return hasCliente && hasDias
  }

  function parseFile(file) {
    setFileError(null)
    const reader = new FileReader()
    reader.onload = e => {
      const wb = XLSX.read(e.target.result, { type: 'array' })
      const ws = wb.Sheets[wb.SheetNames[0]]
      const raw = XLSX.utils.sheet_to_json(ws)
      if (!raw.length || !isValidFile(raw)) {
        setFileError('Este archivo no corresponde al informe de demora entre ventas y cobranzas. Verificá que estés cargando el archivo correcto.')
        return
      }

      const rows = raw.map(r => {
        const get = (...keys) => { for (const k of keys) { const v = r[k]; if (v !== undefined && v !== null && v !== '') return v } return '' }
        const diasRaw   = get('Días de demora', 'Dias de demora', 'DIAS_DE_DEMORA', 'dias_demora')
        const montoRaw  = parseFloat(get('Monto total', 'MONTO_TOTAL', 'monto_total')) || 0
        const cobradoRaw = parseFloat(get('Monto cobrado', 'MONTO_COBRADO', 'monto_cobrado')) || 0
        const saldoRaw  = parseFloat(get('Saldo pendiente', 'SALDO_PENDIENTE', 'saldo_pendiente')) || 0
        const estado    = String(get('Estado', 'ESTADO') || 'Impaga')
        const estadoFinal = cobradoRaw > 0 && saldoRaw > 0 ? 'Parcial' : estado
        return {
          cliente:   String(get('Cliente', 'CLIENTE') || ''),
          nro:       String(get('Nro de comprobante', 'NRO_DE_COMPROBANTE', 'Nro') || ''),
          fecha:     parseExcelDate(get('Fecha de venta', 'FECHA_DE_VENTA', 'fecha_venta')),
          monto:     montoRaw,
          cta:       parseFloat(get('Monto en cuenta corriente', 'MONTO_EN_CUENTA_CORRIENTE')) || 0,
          cobrado:   cobradoRaw,
          saldo:     saldoRaw,
          estado:    estadoFinal,
          dias:      parseInt(diasRaw) || 0,
          fechapago: parseExcelDate(get('Fecha de pago', 'FECHA_DE_PAGO', 'fecha_pago')) || '—',
        }
      })

      setAllRows(rows)
      setFileName(`${file.name} · ${rows.length} comprobantes`)
      setSortCol('dias'); setSortDir(-1); setCurrentPage(1)
      setFilterEstado(''); setFilterDiasMin(''); setFilterCliente('')
    }
    reader.readAsArrayBuffer(file)
  }

  const kpis = useMemo(() => {
    if (!allRows.length) return []
    const impagas = allRows.filter(r => r.estado !== 'Pagada')
    const pagadas  = allRows.filter(r => r.estado === 'Pagada')
    const totalPendiente = impagas.reduce((s, r) => s + r.saldo, 0)
    const diasProm = impagas.length ? Math.round(impagas.reduce((s, r) => s + r.dias, 0) / impagas.length) : 0
    const diasMax  = impagas.length ? Math.max(...impagas.map(r => r.dias)) : 0
    return [
      { label: 'Saldo pendiente total',  value: fmtARS(totalPendiente), cls: 'danger',  sub: `${impagas.length} comprobantes impagos` },
      { label: 'Demora promedio',        value: `${diasProm}d`,          cls: 'warning', sub: 'días en cobros pendientes' },
      { label: 'Mayor demora',           value: `${diasMax}d`,           cls: 'danger',  sub: 'días sin cobrar' },
      { label: 'Cobrado en el período',  value: fmtARS(pagadas.reduce((s, r) => s + r.cobrado, 0)), cls: 'success', sub: `${pagadas.length} comprobantes pagados` },
    ]
  }, [allRows])

  const barsData = useMemo(() => {
    const map = {}
    allRows.filter(r => r.estado !== 'Pagada').forEach(r => { map[r.cliente] = (map[r.cliente] || 0) + r.saldo })
    return Object.entries(map).sort((a, b) => b[1] - a[1]).slice(0, 8)
  }, [allRows])

  const bucketsData = useMemo(() => {
    const impagas = allRows.filter(r => r.estado !== 'Pagada')
    return BUCKETS.map(b => {
      const match = impagas.filter(r => r.dias >= b.min && r.dias <= b.max)
      return { ...b, count: match.length, total: match.reduce((s, r) => s + r.saldo, 0) }
    })
  }, [allRows])

  const filtered = useMemo(() => {
    const diasMin  = parseInt(filterDiasMin) || 0
    const clienteQ = filterCliente.toLowerCase()
    return allRows.filter(r =>
      (!filterEstado || r.estado === filterEstado) &&
      r.dias >= diasMin &&
      (!clienteQ || r.cliente.toLowerCase().includes(clienteQ))
    )
  }, [allRows, filterEstado, filterDiasMin, filterCliente])

  const sorted = useMemo(() => {
    return [...filtered].sort((a, b) => {
      const va = a[sortCol], vb = b[sortCol]
      if (typeof va === 'number') return (va - vb) * sortDir
      return String(va).localeCompare(String(vb)) * sortDir
    })
  }, [filtered, sortCol, sortDir])

  const totalPages = Math.ceil(sorted.length / PAGE_SIZE) || 1
  const safePage   = Math.min(currentPage, totalPages)
  const sliced     = sorted.slice((safePage - 1) * PAGE_SIZE, safePage * PAGE_SIZE)
  const totalSaldo = filtered.reduce((s, r) => s + r.saldo, 0)
  const totalMonto = filtered.reduce((s, r) => s + r.monto, 0)

  function handleSort(col) {
    if (sortCol === col) setSortDir(d => -d)
    else { setSortCol(col); setSortDir(-1) }
    setCurrentPage(1)
  }

  const SortIcon = ({ col }) => (
    <span className="sort-icon">
      {sortCol === col ? (sortDir === 1 ? '↑' : '↓') : '↕'}
    </span>
  )

  if (!allRows.length) {
    return (
      <div className="page">
        <div className="screen-upload">
          <Link to="/" className="back-link">← Volver al inicio</Link>
          <span className="upload-logo">Boxer · Informes</span>
          <h1 className="upload-heading">Demora entre ventas y cobranzas</h1>
          <p className="upload-sub">Cargá el Excel exportado desde Boxer para visualizar el informe de cobranzas</p>
          <p className="upload-boxer-path">
            Descargá el archivo desde: Informes › Informes parciales › Clientes › Demora entre ventas y cobranzas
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
          <p className="dash-title">Demora entre ventas y cobranzas</p>
          <p className="dash-sub">{fileName}</p>
        </div>
        <button className="btn-reload" onClick={() => { setAllRows([]); setFileName('') }}>
          <i className="ti ti-upload" style={{ fontSize: '13px' }}></i> Cargar otro archivo
        </button>
      </div>

      {/* KPIs */}
      <div className="kpi-row">
        {kpis.map(k => (
          <div className="kpi" key={k.label}>
            <p className="kpi-label">{k.label}</p>
            <p className={`kpi-value ${k.cls}`}>{k.value}</p>
            <p className="kpi-sub">{k.sub}</p>
          </div>
        ))}
      </div>

      {/* Panels */}
      <div className="panel-row">
        <div className="panel">
          <p className="panel-title">Clientes con mayor deuda pendiente</p>
          {barsData.length === 0
            ? <p style={{ color: 'var(--text-muted)', fontSize: '13px' }}>Sin deuda pendiente</p>
            : barsData.map(([nombre, val]) => {
                const max = barsData[0][1] || 1
                const pct = Math.round(val / max * 100)
                const label = nombre.length > 18 ? nombre.slice(0, 18) + '…' : nombre
                return (
                  <div className="bar-row" key={nombre}>
                    <span className="bar-name" title={nombre}>{label}</span>
                    <div className="bar-track">
                      <div className="bar-fill" style={{ width: `${pct}%`, background: '#e34948' }}>{fmtARS(val)}</div>
                    </div>
                  </div>
                )
              })
          }
        </div>
        <div className="panel">
          <p className="panel-title">Distribución por días de demora</p>
          {bucketsData.map(b => (
            <div className="bucket-row" key={b.label}>
              <span className="bucket-dot" style={{ background: b.color }}></span>
              <span className="bucket-label">{b.label}</span>
              <span className="bucket-count">{b.count} comp.</span>
              <span className="bucket-val">{fmtARS(b.total)}</span>
            </div>
          ))}
        </div>
      </div>

      {/* Table */}
      <div className="panel">
        <p className="panel-title">Detalle de comprobantes</p>
        <div className="filter-bar">
          <span className="filter-label">Estado</span>
          <select value={filterEstado} onChange={e => { setFilterEstado(e.target.value); setCurrentPage(1) }}>
            <option value="">Todos</option>
            <option value="Impaga">Impaga</option>
            <option value="Pagada">Pagada</option>
            <option value="Parcial">Parcial</option>
          </select>
          <span className="filter-label">Demora mín.</span>
          <input type="number" value={filterDiasMin} placeholder="0" style={{ width: '70px' }}
            onChange={e => { setFilterDiasMin(e.target.value); setCurrentPage(1) }} />
          <span className="filter-label">Buscar cliente</span>
          <input type="text" value={filterCliente} placeholder="Nombre…" style={{ width: '160px' }}
            onChange={e => { setFilterCliente(e.target.value); setCurrentPage(1) }} />
        </div>
        <div className="table-wrap">
          <table>
            <thead>
              <tr>
                <th className={sortCol === 'cliente' ? 'active' : ''} onClick={() => handleSort('cliente')}>Cliente <SortIcon col="cliente" /></th>
                <th className={`num${sortCol === 'nro' ? ' active' : ''}`} onClick={() => handleSort('nro')}>Comprobante <SortIcon col="nro" /></th>
                <th className={sortCol === 'fecha' ? 'active' : ''} onClick={() => handleSort('fecha')}>Fecha venta <SortIcon col="fecha" /></th>
                <th className={`num${sortCol === 'monto' ? ' active' : ''}`} onClick={() => handleSort('monto')}>Monto total <SortIcon col="monto" /></th>
                <th className={`num${sortCol === 'saldo' ? ' active' : ''}`} onClick={() => handleSort('saldo')}>Saldo pendiente <SortIcon col="saldo" /></th>
                <th className={`num${sortCol === 'dias' ? ' active' : ''}`} onClick={() => handleSort('dias')}>Días demora <SortIcon col="dias" /></th>
                <th className={sortCol === 'estado' ? 'active' : ''} onClick={() => handleSort('estado')}>Estado <SortIcon col="estado" /></th>
                <th className={sortCol === 'fechapago' ? 'active' : ''} onClick={() => handleSort('fechapago')}>Fecha pago <SortIcon col="fechapago" /></th>
              </tr>
            </thead>
            <tbody>
              {sliced.map((r, i) => (
                <tr key={i}>
                  <td>{r.cliente}</td>
                  <td className="num" style={{ color: 'var(--text-muted)' }}>{r.nro}</td>
                  <td>{r.fecha}</td>
                  <td className="num">{fmtARS(r.monto)}</td>
                  <td className="num" style={{ fontWeight: 500 }}>{r.saldo > 0 ? fmtARS(r.saldo) : '—'}</td>
                  <td className="num"><span className={`dias-pill ${diasClass(r.dias)}`}>{r.dias}d</span></td>
                  <td><EstadoBadge estado={r.estado} /></td>
                  <td style={{ color: 'var(--text-muted)' }}>{r.fechapago}</td>
                </tr>
              ))}
            </tbody>
            <tfoot>
              <tr>
                <td colSpan={3}>Total ({sorted.length} comprobantes)</td>
                <td className="num">{fmtARS(totalMonto)}</td>
                <td className="num">{fmtARS(totalSaldo)}</td>
                <td colSpan={3}></td>
              </tr>
            </tfoot>
          </table>
        </div>
        <div className="pagination">
          <span>Página {safePage} de {totalPages}</span>
          <button disabled={safePage === 1} onClick={() => setCurrentPage(p => p - 1)}>‹ Anterior</button>
          <button disabled={safePage === totalPages} onClick={() => setCurrentPage(p => p + 1)}>Siguiente ›</button>
        </div>
      </div>
    </div>
  )
}
