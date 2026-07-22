# Visualizador de informes — Boxer

Aplicación React para visualizar informes exportados desde Boxer en formato Excel (.xlsx).

## Informes disponibles

| Informe | Archivo esperado |
|---|---|
| Demora entre ventas y cobranzas | `DemoraVentasCobranzas.xlsx` |
| Deuda con proveedores | `Deuda_pendiente_proveedores.xlsx` |
| Ventas mensuales por empleado | `Informe_ventas_mensual.xlsx` |

## Funcionalidades

- **Página principal** con acceso a cada informe
- **Carga de archivos** por drag & drop o selector
- **Validación** de archivo: detecta si el Excel no corresponde al informe seleccionado
- **KPIs** con métricas clave del período
- **Tablas ordenables** con paginación y filtros
- **Gráficos de barras** y distribuciones
- Navegación entre informes sin recargar la página

## Requisitos

- Node.js 18+
- npm 9+

## Demo

[https://visualizador-de-informes.vercel.app/](https://visualizador-de-informes.vercel.app/)

## Instalación y uso local

```bash
npm install
npm run dev
```

La app queda disponible en `http://localhost:5173`.

## Build para producción

```bash
npm run build
```

Los archivos estáticos se generan en la carpeta `dist/`.

## Stack

- [React 18](https://react.dev/)
- [Vite](https://vitejs.dev/)
- [React Router v6](https://reactrouter.com/)
- [SheetJS (xlsx)](https://sheetjs.com/) — lectura de archivos Excel
- [Tabler Icons](https://tabler.io/icons) — iconografía
