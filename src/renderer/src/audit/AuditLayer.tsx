/**
 * Over the grid: the error indicator's button and menu, the paste-options button, and the loading of
 * error marks for the cells on screen. Triangles and arrows are drawn by the grid (draw.ts).
 */
import { useEffect, useRef, useState, useSyncExternalStore } from 'react'
import { TriangleAlert } from 'lucide-react'
import type { RangeAddress } from '@core/model/address'
import type { ErrorDetails } from '../host/auditOps'
import { docOp, docQuery, isPromise } from '../host/route'
import { gridCtl, subscribeViewport, viewportTick } from '../grid/controller'
import { cellRect, visibleRangeBounds, visibleSpan, type Viewport } from '../grid/layout'
import { mergeRect } from '../grid/render'
import { openMenu } from '../menus/menus'
import { beginEdit } from '../editing/session'
import { Exit } from '../motion/Exit'
import { useDoc } from '../state/doc'
import { useSettings } from '../state/settings'
import { useUi, type MenuItem } from '../state/ui'
import { PasteOptions } from './PasteOptions'
import { loadMarks, trace, useAudit } from './state'
import { errorText } from './parts'

/** The cells on screen and half a screen around them, frozen panes included. */
function windowOf(vp: Viewport): { ranges: RangeAddress[]; seen: { r1: number; r2: number; c1: number; c2: number } } {
  const { rows, cols } = visibleSpan(vp)
  const { frozenRows: fr, frozenCols: fc } = vp.geom
  const padR = Math.min(60, rows.last - rows.first), padC = Math.min(12, cols.last - cols.first)
  const box = (r1: number, r2: number, c1: number, c2: number): RangeAddress => ({ start: { row: Math.max(0, r1), col: Math.max(0, c1) }, end: { row: r2, col: c2 } })
  const main = box(Math.max(fr, rows.first - padR), rows.last + padR, Math.max(fc, cols.first - padC), cols.last + padC)
  const ranges = [main]
  if (fr) ranges.push(box(0, Math.min(fr - 1, 200), main.start.col, main.end.col))
  if (fc) ranges.push(box(main.start.row, main.end.row, 0, Math.min(fc - 1, 60)))
  if (fr && fc) ranges.push(box(0, Math.min(fr - 1, 200), 0, Math.min(fc - 1, 60)))
  return { ranges, seen: { r1: rows.first, r2: rows.last, c1: cols.first, c2: cols.last } }
}

export function AuditLayer(): React.JSX.Element | null {
  useSyncExternalStore(subscribeViewport, viewportTick)
  const sheetId = useDoc((s) => s.activeSheetId)
  const version = useDoc((s) => s.version)
  const wb = useDoc((s) => s.workbook)
  const active = useDoc((s) => s.selection.active)
  const checking = useSettings((s) => s.errorChecking)
  const rules = useSettings((s) => s.errorRules)
  const editing = useUi((s) => !!s.editing)
  const marks = useAudit((s) => s.marks)
  const loaded = useRef<{ key: string; main: RangeAddress } | null>(null)
  const vp = gridCtl.current?.viewport()

  // A query per pause, not per frame: scrolling inside what was checked needs none.
  useEffect(() => {
    const now = gridCtl.current?.viewport()
    if (!now) return
    const { ranges, seen } = windowOf(now)
    const key = `${sheetId}|${version}|${checking}|${JSON.stringify(rules)}`
    const l = loaded.current
    if (l?.key === key && seen.r1 >= l.main.start.row && seen.r2 <= l.main.end.row && seen.c1 >= l.main.start.col && seen.c2 <= l.main.end.col) return
    const t = window.setTimeout(() => {
      loaded.current = { key, main: ranges[0] }
      loadMarks(sheetId, ranges, `${key}|${ranges[0].start.row},${ranges[0].start.col},${ranges[0].end.row},${ranges[0].end.col}`)
    }, 120)
    return () => window.clearTimeout(t)
  })

  const mark = marks.sheetId === sheetId ? marks.items.find((m) => m.row === active.row && m.col === active.col) : undefined
  let button: React.ReactElement | null = null
  const sheet = wb.getSheet(sheetId)
  if (mark && vp && sheet && !editing) {
    const m = sheet.mergeAt(active.row, active.col)
    const rc = m ? mergeRect(vp, m) : cellRect(vp, active.row, active.col)
    if (visibleRangeBounds(vp, m ?? { start: active, end: active })) {
      const x = rc.x - 24 >= vp.geom.headerW ? rc.x - 24 : rc.x + rc.w + 4
      button = <ErrorButton key={`${active.row}:${active.col}`} mark={mark} x={x} y={rc.y + Math.min(0, (rc.h - 20) / 2)} />
    }
  }
  return <><Exit>{button}</Exit><PasteOptions /></>
}

function ErrorButton({ mark, x, y }: { mark: { row: number; col: number; check: ErrorDetails['check'] }; x: number; y: number }): React.JSX.Element {
  const [busy, setBusy] = useState(false)
  const say = (e: unknown) => void useUi.getState().showMessage('Mythra Ledger', errorText(e))
  const open = async (el: HTMLElement): Promise<void> => {
    if (busy) return
    setBusy(true)
    try {
      const d = await docQuery<ErrorDetails>('errorDetails', mark)
      const b = el.getBoundingClientRect()
      openMenu(b.left, b.bottom + 2, errorMenu(d, useDoc.getState().selection.ranges, say), el)
    } catch (e) {
      say(e)
    } finally {
      setBusy(false)
    }
  }
  return (
    <button className="error-button" style={{ left: x, top: y }} data-motion="fade" data-state="open" title="This cell may contain an error" aria-label="Error options" onPointerDown={(e) => e.preventDefault()} onClick={(e) => void open(e.currentTarget)}>
      <TriangleAlert size={13} aria-hidden="true" />
    </button>
  )
}

/** The indicator's menu. A repair or Ignore Error covers the whole selection. */
export function errorMenu(d: ErrorDetails, ranges: RangeAddress[], say: (e: unknown) => void): MenuItem[] {
  const op = (name: string, arg: object) => () => {
    try {
      const r = docOp(name, { ranges, ...arg })
      if (isPromise(r)) r.catch(say)
    } catch (e) { say(e) }
  }
  return [
    { label: d.title, disabled: true },
    { separator: true },
    ...d.fixes.map((f) => ({ label: f.label, action: op('fixError', { fix: f.fix }) })),
    ...(d.check === 'evalError' ? [{ label: 'Trace Error', action: () => trace('error') }, { label: 'Show Calculation Steps…', command: 'formulas.evaluate' }] : []),
    ...(d.check === 'emptyCellReference' ? [{ label: 'Trace Empty Cells', action: () => trace('precedents') }] : []),
    { label: 'Ignore Error', action: op('ignoreError', { check: d.check }) },
    { label: 'Edit in Formula Bar', action: () => void beginEdit({ mode: 'edit', source: 'bar' }) },
    { separator: true },
    { label: 'Error Checking Options…', action: () => useUi.getState().set({ backstage: 'options' }) }
  ]
}
