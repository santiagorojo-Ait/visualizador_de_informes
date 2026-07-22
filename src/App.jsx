import { HashRouter, Routes, Route } from 'react-router-dom'
import Home from './pages/Home'
import DemoraVentasCobranzas from './pages/DemoraVentasCobranzas'
import DeudaProveedores from './pages/DeudaProveedores'
import VentasMensualesEmpleado from './pages/VentasMensualesEmpleado'

export default function App() {
  return (
    <HashRouter>
      <Routes>
        <Route path="/" element={<Home />} />
        <Route path="/demora-ventas-cobranzas" element={<DemoraVentasCobranzas />} />
        <Route path="/deuda-proveedores" element={<DeudaProveedores />} />
        <Route path="/ventas-mensuales-empleado" element={<VentasMensualesEmpleado />} />
      </Routes>
    </HashRouter>
  )
}
