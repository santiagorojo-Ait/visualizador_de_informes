import { Link } from 'react-router-dom'

const reports = [
  {
    path: '/demora-ventas-cobranzas',
    icon: 'ti-clock-dollar',
    title: 'Demora entre ventas y cobranzas',
    desc: 'Analizá el tiempo entre la emisión de comprobantes y su cobro. Identificá clientes con deuda pendiente y demoras críticas.',
    boxerPath: 'Informes › Informes parciales › Clientes › Demora entre ventas y cobranzas',
  },
  {
    path: '/deuda-proveedores',
    icon: 'ti-building-store',
    title: 'Deuda con proveedores',
    desc: 'Visualizá el estado de deuda pendiente con proveedores, clasificada por tipo de comprobante y monto adeudado.',
    boxerPath: 'Informes › Informes parciales › Compras y proveedores › Deuda con proveedores',
  },
  {
    path: '/ventas-mensuales-empleado',
    icon: 'ti-users',
    title: 'Ventas mensuales por empleado',
    desc: 'Compará el desempeño de ventas de cada empleado en el período, desglosado por medio de pago.',
    boxerPath: 'Informes › Informes parciales › Ventas › Ventas mensuales por empleado',
  },
]

export default function Home() {
  return (
    <div>
      <div className="home-header">
        <p className="home-logo">Boxer · Informes</p>
        <h1 className="home-title">Visualizador de informes</h1>
        <p className="home-subtitle">Seleccioná un informe para comenzar</p>
      </div>
      <div className="cards-grid">
        {reports.map(r => (
          <Link key={r.path} to={r.path} className="card">
            <i className={`ti ${r.icon} card-icon`}></i>
            <p className="card-title">{r.title}</p>
            <p className="card-desc">{r.desc}</p>
            <p className="boxer-path">
              Descargá el archivo desde: {r.boxerPath}
            </p>
            <p className="card-cta">Abrir informe →</p>
          </Link>
        ))}
      </div>
    </div>
  )
}
