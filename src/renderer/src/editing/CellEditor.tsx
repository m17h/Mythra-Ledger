/**
 * In-cell editor, positioned over the edited cell. Grows to fit its text.
 */
import { useCallback, useEffect, useState, useSyncExternalStore } from 'react'
import type { DeepReadonly } from '@core/model/styles'
import type { FontStyle } from '@core/model/types'
import { useUi } from '../state/ui'
import { useDoc } from '../state/doc'
import { gridCtl, subscribeViewport, viewportTick } from '../grid/controller'
import { cellRect } from '../grid/layout'
import { lineAt } from '@core/model/rowHeight'
import { fontCss, mergeRect, shownInk } from '../grid/render'
import { isDark, mainColor } from '../grid/fills'
import { canFormatText } from './editState'
import { FormulaInput } from './FormulaInput'
import { MiniToolbar } from './MiniToolbar'
import { RichInput } from './RichInput'

const lines = (f: DeepReadonly<FontStyle>): string =>
  [f.underline ? 'underline' : '', f.strike ? 'line-through' : '', f.underline?.startsWith('double') && !f.strike ? 'double' : ''].join(' ').trim()

export function CellEditor(): React.JSX.Element | null {
  useSyncExternalStore(subscribeViewport, viewportTick)
  const editing = useUi((s) => s.editing)
  const wb = useDoc((s) => s.workbook)
  const [extra, setExtra] = useState({ w: 0, h: 0 })
  // The mini toolbar comes with a selection made by mouse and goes with the next key.
  const [byMouse, setByMouse] = useState(false)
  useEffect(() => {
    const key = () => setByMouse(false)
    window.addEventListener('keydown', key, true)
    return () => window.removeEventListener('keydown', key, true)
  }, [])
  const vp = gridCtl.current?.viewport()
  const zoom = vp?.geom.zoom ?? 1

  const onMeasure = useCallback((el: HTMLElement) => {
    // grow to content: compare scroll size with client size
    const needW = el.scrollWidth - el.clientWidth
    const needH = el.scrollHeight - el.clientHeight
    if (needW > 1 || needH > 1) setExtra((x) => ({ w: x.w + Math.max(0, needW + 8), h: x.h + Math.max(0, needH) }))
  }, [])

  const cellFont = editing?.cellFont
  const gridText = document.documentElement.dataset.theme === 'dark' ? '#FFFFFF' : '#000000'
  const cell = editing ? wb.getSheet(editing.sheetId)?.styleIdAt(editing.row, editing.col) : 0
  const look = useCallback((font: DeepReadonly<FontStyle> | undefined): Partial<CSSStyleDeclaration> => {
    const f = font ?? cellFont ?? {}
    return {
      font: fontCss(f, wb, zoom).font,
      lineHeight: '1.25',
      color: f.color ? shownInk(wb.color(f.color), wb.shownStyle(cell ?? 0), wb, { text: gridText }) : 'var(--auto-ink)',
      textDecoration: lines(f) || 'none',
      verticalAlign: f.vertAlign === 'superscript' ? 'super' : f.vertAlign === 'subscript' ? 'sub' : 'baseline'
    }
  }, [wb, zoom, cellFont, cell, gridText])

  if (!editing || !vp) return null
  const sheet = wb.getSheet(editing.sheetId)
  if (!sheet) return null
  const m = sheet.mergeAt(editing.row, editing.col)
  const rc = m ? mergeRect(vp, m) : cellRect(vp, editing.row, editing.col)
  const st = wb.shownStyle(sheet.styleIdAt(editing.row, editing.col))
  const { font, px } = fontCss(st.font ?? {}, wb, zoom)
  const wrap = !!st.alignment?.wrapText
  const maxW = Math.max(rc.w, vp.width - rc.x - 4)
  const width = Math.min(maxW, rc.w + 1 + (wrap ? 0 : extra.w))
  const height = Math.min(vp.height - rc.y - 2, rc.h + 1 + extra.h)
  const fill = mainColor(st.fill)
  // Explicit cell colours are kept; "automatic" ones follow the grid theme (light text in dark mode).
  const auto = fill && !isDark(fill) ? '#000000' : 'var(--grid-text)'
  const ink = st.font?.color ? shownInk(st.font.color, st, wb, { text: gridText }) : auto
  const style: React.CSSProperties = {
    left: rc.x - 1,
    top: rc.y - 1,
    width: Math.max(width, 20),
    height: Math.max(height, 18),
    font,
    lineHeight: lineAt(px, zoom) / px,
    color: ink,
    background: fill ?? 'var(--grid-bg)',
    ['--cell-ink' as string]: ink,
    ['--auto-ink' as string]: auto,
    textDecoration: (st.font && lines(st.font)) || undefined,
    whiteSpace: wrap ? 'pre-wrap' : 'pre'
  }
  const rich = !!editing.runs && canFormatText(editing)
  const mini = byMouse && editing.source === 'cell' && editing.selEnd > editing.selStart && canFormatText(editing)
  return (
    <>
      <div style={{ display: 'contents' }} onMouseUp={() => setByMouse(true)}>
        {rich
          // Runs stand on their own: lines under or through the cell's text are not theirs.
          ? <RichInput className="cell-editor" style={{ ...style, textDecoration: undefined }} look={look} lookKey={`${zoom}|${wb.theme.name}|${wb.theme.colorScheme}|${wb.theme.fontScheme}`} onMeasure={onMeasure} ariaLabel="Cell editor" />
          : <FormulaInput source="cell" className="cell-editor" style={style} onMeasure={onMeasure} ariaLabel="Cell editor" />}
      </div>
      {mini && <MiniToolbar x={Math.max(4, Math.min(rc.x, vp.width - 440))} y={rc.y > 44 ? rc.y - 40 : rc.y + height + 6} />}
    </>
  )
}
