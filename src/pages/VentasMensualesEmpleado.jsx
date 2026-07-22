import { useState, useMemo } from 'react'
import * as XLSX from 'xlsx'
import { Link } from 'react-router-dom'
import { fmtARS, fmtPct, cap } from '../utils'

const COLORS = ['#3987e5','#eb6834','#1baf7a','#eda100','#e87ba4','#008300','#4a3aa7','#e34948']

export default function VentasMensualesEmpleado() {
  const [data, setData]         = useState(null)
  const [fileName, setFileName] = useState('')
  const [count, setCount]       = useState(0)
  const [dragOver, setDragOver] = useState(false)
  const [fileError, setFileError] = useState(null)

  function isValidFile(rows) {
    if (!rows.length) return false
    const keys = Object.keys(rows[0])
    const hasEmpleado = keys.some(k => k.toUpperCase().includes('NOMBRE') || k.toUpperCase().includes('APELLIDO'))
    const hasMedio    = keys.some(k => k.toUpperCase().includes('MEDIO') || k.toUpperCase().includes('PAGO'))
    const hasTotal    = keys.some(k => k.toUpperCase() === 'TOTAL')
    return hasEmpleado && (hasMedio || hasTotal)
  }

  function parseFile(file) {
    setFileError(null)
    const reader = new FileReader()
    reader.onload = e => {
      const wb  = XLSX.read(e.target.result, { type: 'array' })
      const ws  = wb.Sheets[wb.SheetNames[0]]
      const raw = XLSX.utils.sheet_to_json(ws)
      if (!raw.length) return

      const rows = raw.map(r => {
        const out = {}
        Object.keys(r).forEach(k => { out[k.replace(/[\s_]/g, '_').toUpperCase()] = r[k] })
        return out
      })
      if (!isValidFile(rows)) {
        setFileError('Este archivo no corresponde al informe de ventas mensuales por empleado. Verificá que estés cargando el archivo correcto.')
        return
      }

      const byEmpleado = {}, byMedio = {}
      let total = 0
      rows.forEach(r => {
        const nombre = (cap(r.NOMBRE || '') + ' ' + cap(r.APELLIDO || '')).trim()
        const medio  = r.MEDIO_PAGO || ''
        const val    = parseFloat(r.TOTAL) || 0
        total += val
        if (!byEmpleado[nombre]) byEmpleado[nombre] = { total: 0, medios: {} }
        byEmpleado[nombre].total += val
        byEmpleado[nombre].medios[medio] = (byEmpleado[nombre].medios[medio] || 0) + val
        byMedio[medio] = (byMedio[medio] || 0) + val
      })

      const empleados = Object.entries(byEmpleado)
        .map(([nombre, d]) => ({ nombre, ...d }))
        .sort((a, b) => b.total - a.total)
      const medios = Object.entries(byMedio)
        .map(([medio, val]) => ({ medio, val }))
        .sort((a, b) => b.val - a.val)

      setData({ empleados, medios, total })
      setFileName(file.name)
      setCount(raw.length)
    }
    reader.readAsArrayBuffer(file)
  }

  const kpis = useMemo(() => {
    if (!data) return []
    const { empleados, medios, total } = data
    return [
      { label: 'Total vendido',   value: fmtARS(total),            sub: 'todos los empleados' },
      { label: 'Empleados',       value: empleados.length,          sub: 'con ventas en el período' },
      { label: 'Líder de ventas', value: empleados[0]?.nombre.split(' ')[0] || '—', sub: empleados[0] ? fmtARS(empleados[0].total) : '' },
      { label: 'Medios de pago',  value: medios.length,             sub: 'distintos utilizados' },
    ]
  }, [data])

  if (!data) {
    return (
      <div className="page">
        <div className="screen-upload">
          <Link to="/" className="back-link">← Volver al inicio</Link>
          <span className="upload-logo">Boxer · Informes</span>
          <h1 className="upload-heading">Ventas mensuales por empleado</h1>
          <p className="upload-sub">Cargá el Excel exportado desde Boxer para visualizar el informe</p>
          <p className="upload-boxer-path">
            Descargá el archivo desde: Informes › Informes parciales › Ventas › Ventas mensuales por empleado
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

  const { empleados, medios, total } = data
  const allMedios = medios.map(m => m.medio)
  const maxVal    = empleados[0]?.total || 1

  return (
    <div className="page">
      <div className="dash-header">
        <div className="dash-header-left">
          <Link to="/" className="back-link" style={{ marginBottom: '4px' }}>← Volver al inicio</Link>
          <p className="dash-title">Ventas mensuales por empleado</p>
          <p className="dash-sub">{fileName} · {count} registros</p>
        </div>
        <button className="btn-reload" onClick={() => { setData(null); setFileName(''); setCount(0) }}>
          <i className="ti ti-upload" style={{ fontSize: '13px' }}></i> Cargar otro archivo
        </button>
      </div>

      <div className="kpi-row">
        {kpis.map(k => (
          <div className="kpi" key={k.label}>
            <p className="kpi-label">{k.label}</p>
            <p className="kpi-value">{k.value}</p>
            <p className="kpi-sub">{k.sub}</p>
          </div>
        ))}
      </div>

      <div className="panel-row">
        <div className="panel">
          <p className="panel-title">Ventas por empleado</p>
          {empleados.slice(0, 8).map((e, i) => {
            const pct   = Math.round(e.total / maxVal * 100)
            const label = e.nombre.length > 13 ? e.nombre.slice(0, 13) + '…' : e.nombre
            return (
              <div className="bar-row" key={e.nombre}>
                <span className="bar-name" title={e.nombre}>{label}</span>
                <div className="bar-track">
                  <div className="bar-fill" style={{ width: `${pct}%`, background: COLORS[i % COLORS.length] }}>{fmtARS(e.total)}</div>
                </div>
              </div>
            )
          })}
        </div>
        <div className="panel">
          <p className="panel-title">Medios de pago</p>
          {medios.map((m, i) => (
            <div className="mp-row" key={m.medio}>
              <span className="mp-dot" style={{ background: COLORS[i % COLORS.length] }}></span>
              <span className="mp-name">{m.medio}</span>
              <span className="mp-pct">{fmtPct(m.val / total)}</span>
              <span className="mp-val">{fmtARS(m.val)}</span>
            </div>
          ))}
        </div>
      </div>

      <div className="panel">
        <p className="panel-title">Detalle por empleado y medio de pago</p>
        <div className="table-wrap">
          <table>
            <thead>
              <tr>
                <th>Empleado</th>
                {allMedios.map(m => <th key={m} className="num">{m}</th>)}
                <th className="num">Total</th>
              </tr>
            </thead>
            <tbody>
              {empleados.map(e => (
                <tr key={e.nombre}>
                  <td>{e.nombre}</td>
                  {allMedios.map(m => (
                    <td key={m} className="num">{e.medios[m] ? fmtARS(e.medios[m]) : '—'}</td>
                  ))}
                  <td className="num" style={{ fontWeight: 500 }}>{fmtARS(e.total)}</td>
                </tr>
              ))}
            </tbody>
            <tfoot>
              <tr>
                <td>Total</td>
                {allMedios.map(m => (
                  <td key={m} className="num">{fmtARS(empleados.reduce((s, e) => s + (e.medios[m] || 0), 0))}</td>
                ))}
                <td className="num">{fmtARS(total)}</td>
              </tr>
            </tfoot>
          </table>
        </div>
      </div>
    </div>
  )
}
