/**
 * In-cell editor, positioned over the edited cell. Grows to fit its text.
 */
import { useCallback, useState, useSyncExternalStore } from 'react'
import { useUi } from '../state/ui'
import { useDoc } from '../state/doc'
import { gridCtl, subscribeViewport, viewportTick } from '../grid/controller'
import { cellRect } from '../grid/layout'
import { cssFont, mergeRect } from '../grid/render'
import { FormulaInput } from './FormulaInput'

export function CellEditor(): React.JSX.Element | null {
  useSyncExternalStore(subscribeViewport, viewportTick)
  const editing = useUi((s) => s.editing)
  const wb = useDoc((s) => s.workbook)
  const [extra, setExtra] = useState({ w: 0, h: 0 })
  const vp = gridCtl.current?.viewport()

  const onMeasure = useCallback((el: HTMLTextAreaElement) => {
    // grow to content: compare scroll size with client size
    const needW = el.scrollWidth - el.clientWidth
    const needH = el.scrollHeight - el.clientHeight
    if (needW > 1 || needH > 1) setExtra((x) => ({ w: x.w + Math.max(0, needW + 8), h: x.h + Math.max(0, needH) }))
  }, [])

  if (!editing || !vp) return null
  const sheet = wb.getSheet(editing.sheetId)
  if (!sheet) return null
  const m = sheet.mergeAt(editing.row, editing.col)
  const rc = m ? mergeRect(vp, m) : cellRect(vp, editing.row, editing.col)
  const st = wb.styles.get(sheet.styleIdAt(editing.row, editing.col))
  const { font } = cssFont(st, wb, vp.geom.zoom)
  const wrap = !!st.alignment?.wrapText
  const maxW = Math.max(rc.w, vp.width - rc.x - 4)
  const width = Math.min(maxW, rc.w + 1 + (wrap ? 0 : extra.w))
  const height = Math.min(vp.height - rc.y - 2, rc.h + 1 + extra.h)
  const style: React.CSSProperties = {
    left: rc.x - 1,
    top: rc.y - 1,
    width: Math.max(width, 20),
    height: Math.max(height, 18),
    font,
    // Explicit cell colours are kept; "automatic" ones follow the grid theme (light text in dark mode).
    color: st.font?.color ?? 'var(--grid-text)',
    background: st.fill?.color ?? 'var(--grid-bg)',
    ['--cell-ink' as string]: st.font?.color ?? 'var(--grid-text)',
    textDecoration: [st.font?.underline ? 'underline' : '', st.font?.strike ? 'line-through' : ''].join(' ').trim() || undefined,
    whiteSpace: wrap ? 'pre-wrap' : 'pre'
  }
  return <FormulaInput source="cell" className="cell-editor" style={style} onMeasure={onMeasure} ariaLabel="Cell editor" />
}
