/** Using form controls with the pointer: pressing, choosing, scrolling. What it does to cells is in core (operateControl). */
import { useEffect, useRef } from 'react'
import { CONTROL_ROW, controlState, limits, thumbOf, type ControlAct } from '@core/shapes/controls'
import type { LiveData } from '@core/shapes/live'
import type { ShapeDef } from '@core/shapes/types'
import { objectsCmd } from '../host/cmd'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { focusGrid } from '../grid/controller'
import { runMacro } from '../automate/automateActions'

export const MACRO_NOTE = 'Macros do not run in this app. The macro stays in the file and runs in Excel.'
const act = (sheetId: string, id: string, a: ControlAct): void => objectsCmd.operateControl(useDoc.getState().workbook, sheetId, id, a)
const shapeNow = (sheetId: string, id: string) => useDoc.getState().workbook.getSheet(sheetId)?.props.shapes?.find((s) => s.id === id)

/** The pointer went down on a control that is not selected. `open` shows the list of a combo box. */
export function pressControl(e: React.PointerEvent, sheetId: string, s: ShapeDef, live: () => LiveData, zoom: number, open: () => void): void {
  const part = (e.target as Element).closest('[data-part]')?.getAttribute('data-part') ?? '', c = s.control!, root = (e.target as Element).closest('[data-oid]') as HTMLElement | null
  const macro = () => { if (s.macro && !runMacro(s.macro)) void useUi.getState().showMessage('Mythra Ledger', `${s.name ?? 'This control'} runs the macro “${s.macro.replace(/^\[\d+\]!/, '')}”. ${MACRO_NOTE}`) }
  const up = (fn: (e: PointerEvent) => void) => window.addEventListener('pointerup', fn, { once: true })
  if (c.type === 'listBox') return // its entries answer to clicks, so that it can be scrolled
  if (part === 'press') return up((u) => { if (root?.contains(u.target as Node)) { if (c.type !== 'button') act(sheetId, s.id, { part: 'press' }); macro() } })
  if (part === 'drop') return open()
  if (part !== 'up' && part !== 'down' && part !== 'track' && part !== 'thumb') return
  const { min, max, step, page } = limits(c), across = !!c.horizontal, box = root!.getBoundingClientRect(), length = (across ? box.width : box.height) / zoom
  const at = (m: { clientX: number; clientY: number }) => (across ? m.clientX - box.left : m.clientY - box.top) / zoom, value = () => controlState(shapeNow(sheetId, s.id) ?? s, live()).value ?? min
  if (part === 'thumb') {
    const from = at(e), was = value(), t = thumbOf(c, was, length), thumb = e.target as HTMLElement
    let to = was
    const move = (m: PointerEvent) => {
      to = Math.round(Math.max(min, Math.min(max, was + ((at(m) - from) * (max - min)) / Math.max(1, t.track - t.size))) / step) * step
      thumb.style[across ? 'left' : 'top'] = `${thumbOf(c, to, length).at}px`
    }
    window.addEventListener('pointermove', move)
    return up(() => { window.removeEventListener('pointermove', move); if (to !== was) act(sheetId, s.id, { part: 'set', value: to }); macro() })
  }
  const by = part === 'up' ? step : part === 'down' ? -step : at(e) > thumbOf(c, value(), length).at ? page : -page
  // Held down it goes on; the value it counts from is its own, the cell may still be on its way.
  let now = value()
  const go = () => { const next = Math.max(min, Math.min(max, now + by)); if (next !== now) act(sheetId, s.id, { part: 'set', value: (now = next) }) }
  go()
  let timer = window.setTimeout(function again() { go(); timer = window.setTimeout(again, 90) }, 400)
  up(() => { window.clearTimeout(timer); macro() })
}
/** A click on an entry of a list box. */
export function clickControl(e: React.MouseEvent, sheetId: string, s: ShapeDef): void {
  const m = /^item:(\d+)$/.exec((e.target as Element).closest('[data-part]')?.getAttribute('data-part') ?? '')
  if (m && s.control?.type === 'listBox') act(sheetId, s.id, { part: 'pick', index: Number(m[1]) })
}

/** The open list of a combo box. */
export function ComboList({ sheetId, shape, live, zoom, style, onClose }: { sheetId: string; shape: ShapeDef; live: LiveData; zoom: number; style: React.CSSProperties; onClose: () => void }): React.JSX.Element {
  const items = live.lists[shape.control!.range ?? ''] ?? [], chosen = controlState(shape, live).selected ?? 0, root = useRef<HTMLDivElement>(null)
  const row = Math.max(14, CONTROL_ROW * zoom), lines = Math.max(1, Math.min(items.length, shape.control!.lines ?? 8))
  useEffect(() => {
    root.current?.querySelector('.active')?.scrollIntoView({ block: 'nearest' })
    const off = (e: Event) => { if (!root.current?.contains(e.target as Node)) onClose() }
    const key = (e: KeyboardEvent) => { if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); onClose() } }
    window.addEventListener('pointerdown', off, true); window.addEventListener('keydown', key, true)
    return () => { window.removeEventListener('pointerdown', off, true); window.removeEventListener('keydown', key, true) }
  }, []) // eslint-disable-line react-hooks/exhaustive-deps
  return (
    <div ref={root} className="obj-combo" role="listbox" aria-label={shape.name} style={{ ...style, maxHeight: lines * row + 2, fontSize: 10.67 * zoom }}>
      {items.map((t, i) => (
        <div key={i} role="option" aria-selected={i + 1 === chosen} className={i + 1 === chosen ? 'active' : ''} style={{ height: row, lineHeight: `${row}px` }} onPointerDown={(e) => { e.preventDefault(); e.stopPropagation() }}
          onClick={() => { onClose(); act(sheetId, shape.id, { part: 'pick', index: i + 1 }); focusGrid() }}>{t || '\u00a0'}</div>
      ))}
      {!items.length && <div className="none">No entries</div>}
    </div>
  )
}
