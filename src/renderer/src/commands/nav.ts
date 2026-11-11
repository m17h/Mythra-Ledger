/**
 * Selection/navigation actions bound to the current doc state.
 */
import { MAX_COLS, MAX_ROWS, normalizeRange, type CellAddress, type RangeAddress } from '@core/model/address'
import type { Sheet } from '@core/model/sheet'
import { useDoc, activeSheet, type Selection } from '../state/doc'
import { revealCell, gridCtl } from '../grid/controller'
import {
  clampAddr,
  currentRegion,
  expandForMerges,
  extendTo,
  findDataEdge,
  moveWithinSelection,
  selectionFocus,
  stepAddr,
  stepOverMerge,
  type AxisHidden
} from '../grid/selection'
import { visibleSpan } from '../grid/layout'

export function hiddenOf(sheet: Sheet): AxisHidden {
  return { rowHidden: (r) => sheet.hiddenRows.has(r), colHidden: (c) => sheet.hiddenCols.has(c) }
}

/** Single-cell selection (expanded to its merge). */
export function selectCell(addr: CellAddress, reveal = true): void {
  const sheet = activeSheet()
  const a = clampAddr(addr)
  const m = sheet.mergeAt(a.row, a.col)
  const sel: Selection = m ? { active: m.start, ranges: [m] } : { active: a, ranges: [{ start: a, end: a }] }
  useDoc.getState().setSelection(sel)
  if (reveal) revealCell(a)
}

export function selectRange(range: RangeAddress, active?: CellAddress, reveal = true): void {
  const sheet = activeSheet()
  const r = expandForMerges(sheet.props.merges, range)
  const a = active ?? r.start
  useDoc.getState().setSelection({ active: a, ranges: [r] })
  if (reveal) revealCell(a)
}

export function moveActive(dRow: number, dCol: number, opts: { extend?: boolean; jump?: boolean } = {}): void {
  const st = useDoc.getState()
  const sheet = activeSheet()
  const hidden = hiddenOf(sheet)
  const merges = sheet.props.merges
  const sel = st.selection
  if (opts.extend) {
    const focus = selectionFocus(sel)
    const to = opts.jump ? findDataEdge(sheet, focus, dRow, dCol, hidden) : stepAddr(focus, dRow, dCol, hidden)
    const next = extendTo(sel, to, merges)
    st.setSelection(next)
    revealCell(to)
    return
  }
  const to = opts.jump ? findDataEdge(sheet, sel.active, dRow, dCol, hidden) : stepOverMerge(merges, sel.active, dRow, dCol, hidden)
  selectCell(to)
}

/** Enter/Tab movement: inside a multi-cell selection it wraps without collapsing. */
/**
 * Excel's "Tab then Enter" data entry: after typing across a row with Tab, Enter returns to the
 * column where the Tab run started, one row down. Any other move (click, arrows) breaks the run,
 * which we detect by the active cell no longer being where the last Tab left it.
 */
let tabRun: { sheetId: string; originCol: number; expected: CellAddress } | null = null

export function moveAfterCommit(dir: 'down' | 'up' | 'right' | 'left'): void {
  const st = useDoc.getState()
  const sheet = activeSheet()
  const within = moveWithinSelection(st.selection, dir, sheet.props.merges)
  if (within) {
    tabRun = null
    st.setSelection(within)
    revealCell(within.active)
    return
  }
  const a = st.selection.active
  const inRun = !!tabRun && tabRun.sheetId === st.activeSheetId && tabRun.expected.row === a.row && tabRun.expected.col === a.col
  if (dir === 'right' || dir === 'left') {
    const originCol = inRun ? tabRun!.originCol : a.col
    moveActive(0, dir === 'right' ? 1 : -1)
    tabRun = { sheetId: st.activeSheetId, originCol, expected: useDoc.getState().selection.active }
    return
  }
  if (dir === 'down' && inRun) {
    const originCol = tabRun!.originCol
    tabRun = null
    selectCell({ row: Math.min(MAX_ROWS - 1, a.row + 1), col: originCol })
    return
  }
  tabRun = null
  const d = { down: [1, 0], up: [-1, 0], right: [0, 1], left: [0, -1] }[dir]
  moveActive(d[0], d[1])
}

export function pageMove(dir: 1 | -1, opts: { extend?: boolean; horizontal?: boolean } = {}): void {
  const vp = gridCtl.current?.viewport()
  const span = vp ? visibleSpan(vp) : { rows: { first: 0, last: 30 }, cols: { first: 0, last: 10 } }
  const n = opts.horizontal ? Math.max(1, span.cols.last - span.cols.first) : Math.max(1, span.rows.last - span.rows.first)
  const st = useDoc.getState()
  const from = opts.extend ? selectionFocus(st.selection) : st.selection.active
  const to = clampAddr(opts.horizontal ? { row: from.row, col: from.col + dir * n } : { row: from.row + dir * n, col: from.col })
  if (opts.extend) {
    st.setSelection(extendTo(st.selection, to, activeSheet().props.merges))
    revealCell(to)
  } else selectCell(to)
}

export function goHome(opts: { ctrl?: boolean; extend?: boolean } = {}): void {
  const st = useDoc.getState()
  const sheet = activeSheet()
  const fr = sheet.props.freeze?.rows ?? 0
  const fc = sheet.props.freeze?.cols ?? 0
  const from = opts.extend ? selectionFocus(st.selection) : st.selection.active
  const to = opts.ctrl ? { row: fr, col: fc } : { row: from.row, col: fc }
  if (opts.extend) {
    st.setSelection(extendTo(st.selection, to, sheet.props.merges))
    revealCell(to)
  } else selectCell(to)
}

/** Ctrl+End: last used cell. */
export function goEnd(extend = false): void {
  const sheet = activeSheet()
  const used = sheet.usedRange()
  const to = used ? used.end : { row: 0, col: 0 }
  const st = useDoc.getState()
  if (extend) {
    st.setSelection(extendTo(st.selection, to, sheet.props.merges))
    revealCell(to)
  } else selectCell(to)
}

export function selectAll(): void {
  const st = useDoc.getState()
  const sheet = activeSheet()
  const sel = st.selection
  const region = currentRegion(sheet, sel.active)
  const cur = sel.ranges[sel.ranges.length - 1]
  const isRegion = region && cur && cur.start.row === region.start.row && cur.start.col === region.start.col && cur.end.row === region.end.row && cur.end.col === region.end.col
  if (region && !isRegion && sel.ranges.length === 1) {
    st.setSelection({ active: sel.active, ranges: [region] })
    return
  }
  st.setSelection({ active: sel.active, ranges: [{ start: { row: 0, col: 0 }, end: { row: MAX_ROWS - 1, col: MAX_COLS - 1 } }] })
}

export function selectColumns(extendRow = false): void {
  const st = useDoc.getState()
  const sel = st.selection
  const ranges = sel.ranges.map((r) =>
    extendRow
      ? { start: { row: r.start.row, col: 0 }, end: { row: r.end.row, col: MAX_COLS - 1 } }
      : { start: { row: 0, col: r.start.col }, end: { row: MAX_ROWS - 1, col: r.end.col } }
  )
  st.setSelection({ active: sel.active, ranges })
}

export { normalizeRange }
