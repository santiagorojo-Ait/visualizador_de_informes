export const fmtARS = v => '$' + Math.round(Math.abs(v)).toLocaleString('es-AR')
export const fmtPct = v => (v * 100).toFixed(1) + '%'
export const cap = s => s ? s.charAt(0).toUpperCase() + s.slice(1).toLowerCase() : ''

export function parseExcelDate(v) {
  if (!v) return null
  if (typeof v === 'number') {
    const d = new Date(Math.round((v - 25569) * 86400 * 1000))
    return d.toLocaleDateString('es-AR')
  }
  return String(v).split(' ')[0]
}
