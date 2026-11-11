/**
 * DOM overlays positioned over cells: data-validation dropdown arrow + list,
 * input prompt, and the Auto Fill Options button.
 */
import { useEffect, useState, useSyncExternalStore } from 'react'
import * as cmd from '@core/commands'
import { autoFill, type FillMode } from '@core/commands/fill'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { gridCtl, subscribeViewport, viewportTick, focusGrid } from './controller'
import { cellRect, rangeRect } from './layout'
import { mergeRect } from './render'
import { listValues, validationAt } from './validation'
import { openMenu } from '../menus/menus'
import { Exit } from '../motion/Exit'

export function GridOverlays(): React.JSX.Element | null {
  useSyncExternalStore(subscribeViewport, viewportTick)
  const wb = useDoc((s) => s.workbook)
  const sheetId = useDoc((s) => s.activeSheetId)
  const sel = useDoc((s) => s.selection)
  useDoc((s) => s.version)
  const editing = useUi((s) => s.editing)
  const lastFill = useUi((s) => s.lastFill)
  const [listOpen, setListOpen] = useState(false)
  const [listIndex, setListIndex] = useState(0)
  const vp = gridCtl.current?.viewport()
  const sheet = wb.getSheet(sheetId)

  useEffect(() => setListOpen(false), [sel.active.row, sel.active.col, sheetId])
  useEffect(() => {
    const h = () => setListOpen(true)
    window.addEventListener('cellar:openValidationList', h)
    return () => window.removeEventListener('cellar:openValidationList', h)
  }, [])
  // a new selection hides the auto fill options button
  useEffect(() => {
    const lf = useUi.getState().lastFill
    if (lf && (sel.ranges.length !== 1 || sel.ranges[0].end.row !== lf.target.end.row || sel.ranges[0].end.col !== lf.target.end.col)) useUi.getState().set({ lastFill: null })
  }, [sel])

  if (!vp || !sheet) return null
  const a = sel.active
  const dv = validationAt(sheet, a.row, a.col)
  const m = sheet.mergeAt(a.row, a.col)
  const rc = m ? mergeRect(vp, m) : cellRect(vp, a.row, a.col)
  const inView = rc.x >= vp.geom.headerW - 1 && rc.y >= vp.geom.headerH - 1 && rc.x < vp.width && rc.y < vp.height
  const showArrow = dv && dv.type === 'list' && dv.showDropdown !== false && !editing && inView
  const values = showArrow && listOpen ? listValues(wb, sheet, dv, a) : []
  const choose = (v: string) => {
    cmd.setCellInput(wb, sheetId, a.row, a.col, v)
    setListOpen(false)
    focusGrid()
  }
  const prompt = dv && (dv.prompt || dv.promptTitle) && !editing && inView && !listOpen

  let fillBtn: React.ReactElement | null = null
  if (lastFill && lastFill.sheetId === sheetId && !editing) {
    const r = rangeRect(vp, lastFill.target)
    const x = r.x + r.w + 2
    const y = r.y + r.h + 2
    if (x < vp.width - 10 && y < vp.height - 10) {
      const redo = (mode: FillMode, what: 'all' | 'formats' | 'values' = 'all') => {
        wb.undo()
        autoFill(wb, sheetId, lastFill.source, lastFill.target, { mode, what })
        useUi.getState().set({ lastFill })
      }
      fillBtn = (
        <button
          className="autofill-options"
          style={{ left: x, top: y }}
          data-motion="fade"
          data-state="open"
          title="Auto Fill Options"
          aria-label="Auto Fill Options"
          onClick={(e) => {
            const b = (e.currentTarget as HTMLElement).getBoundingClientRect()
            openMenu(b.left, b.bottom + 2, [
              { label: 'Copy Cells', action: () => redo('copy') },
              { label: 'Fill Series', action: () => redo('series') },
              { label: 'Fill Formatting Only', action: () => redo('copy', 'formats') },
              { label: 'Fill Without Formatting', action: () => redo('auto', 'values') }
            ])
          }}
        >
          ⊞▾
        </button>
      )
    }
  }

  return (
    <>
      {showArrow && (
        <button
          className="dv-arrow"
          style={{ left: rc.x + rc.w + 1, top: rc.y + rc.h - Math.min(rc.h, 20) }}
          aria-label="Show list"
          onPointerDown={(e) => {
            e.preventDefault()
            setListIndex(0)
            setListOpen((o) => !o)
          }}
        >
          ▾
        </button>
      )}
      <Exit>{showArrow && listOpen && (
        <ul
          className="dv-list"
          role="listbox"
          tabIndex={-1}
          data-motion="pop"
          data-state="open"
          style={{ left: rc.x, top: rc.y + rc.h + 1, minWidth: rc.w + 20 }}
          ref={(el) => el?.focus()}
          onKeyDown={(e) => {
            if (e.key === 'ArrowDown') setListIndex((i) => Math.min(values.length - 1, i + 1))
            else if (e.key === 'ArrowUp') setListIndex((i) => Math.max(0, i - 1))
            else if (e.key === 'Enter' && values[listIndex] !== undefined) choose(values[listIndex])
            else if (e.key === 'Escape') {
              setListOpen(false)
              focusGrid()
            } else return
            e.preventDefault()
            e.stopPropagation()
          }}
        >
          {values.length === 0 && <li className="empty">(no items)</li>}
          {values.map((v, i) => (
            <li key={i} role="option" aria-selected={i === listIndex} className={i === listIndex ? 'active' : ''} onMouseEnter={() => setListIndex(i)} onMouseDown={(e) => { e.preventDefault(); choose(v) }}>
              {v}
            </li>
          ))}
        </ul>
      )}</Exit>
      <Exit>{prompt && (
        <div className="dv-prompt" style={{ left: rc.x + 8, top: rc.y + rc.h + 6 }} data-motion="fade" data-state="open">
          {dv.promptTitle && <b>{dv.promptTitle}</b>}
          {dv.prompt && <div>{dv.prompt}</div>}
        </div>
      )}</Exit>
      <Exit>{fillBtn}</Exit>
    </>
  )
}
