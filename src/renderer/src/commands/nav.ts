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
  currentRegionAsync,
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
import { isCellLocked, isSelectable, protectionOf } from '@core/model/protection'
import { useUi } from '../state/ui'
import { hostFor } from '../host/session'
import { tableAt } from '@core/model/tables'
import { cmd } from '../host/cmd'
import { tableTabTarget } from '../tables/tableModel'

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
  const host = opts.jump ? hostFor(st.workbook) : null
  if (host) {
    // DocumentHost: data edges can lie far outside the cached tiles; ask the host.
    const from = opts.extend ? selectionFocus(st.selection) : st.selection.active
    const token = { sel: st.selection, sheet: st.activeSheetId, wb: st.workbook }
    void host.query<CellAddress>('edge', { from, dRow, dCol }).then((to) => {
      const now = useDoc.getState()
      if (now.selection !== token.sel || now.activeSheetId !== token.sheet || now.workbook !== token.wb) return
      if (opts.extend) {
        now.setSelection(extendTo(now.selection, to, activeSheet().props.merges))
        revealCell(to)
      } else selectCell(to)
    }, () => {})
    return
  }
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
  let to = opts.jump ? findDataEdge(sheet, sel.active, dRow, dCol, hidden) : stepOverMerge(merges, sel.active, dRow, dCol, hidden)
  // Locked cells that may not be selected are passed over.
  for (let i = 0; i < 4096 && !isSelectable(st.workbook, sheet, to.row, to.col); i++) {
    const next = stepOverMerge(merges, to, dRow, dCol, hidden)
    if (next.row === to.row && next.col === to.col) return
    to = next
  }
  selectCell(to)
}

/** On a protected sheet Tab goes from one unlocked cell to the next, row by row and around the end. */
function nextUnlocked(sheet: Sheet, from: CellAddress, dir: 'right' | 'left'): CellAddress | null {
  if (!protectionOf(sheet)) return null
  const used = sheet.usedRange(), wb = useDoc.getState().workbook, hidden = hiddenOf(sheet)
  if (!used) return null
  const a = used.start, w = used.end.col - a.col + 1, total = w * (used.end.row - a.row + 1), step = dir === 'right' ? 1 : -1
  // Position of `from` in reading order; outside the used cells, the nearest place to go on from.
  const at = (from.row - a.row) * w + (step > 0 ? Math.max(-1, Math.min(from.col - a.col, w - 1)) : Math.max(0, Math.min(from.col - a.col, w)))
  let i = step > 0 ? Math.max(-1, Math.min(at, total - 1)) : Math.max(0, Math.min(at, total))
  for (let k = 0; k < Math.min(total, 200_000); k++) {
    i = (i + step + total) % total
    const row = a.row + Math.floor(i / w), col = a.col + (i % w)
    if (hidden.rowHidden(row) || hidden.colHidden(col)) continue
    const m = sheet.mergeAt(row, col)
    if (m && (m.start.row !== row || m.start.col !== col)) continue
    if (!isCellLocked(wb, sheet, row, col)) return { row, col }
  }
  return null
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
  if (dir === 'right' || dir === 'left') {
    const next = nextUnlocked(sheet, a, dir)
    if (next) {
      tabRun = null
      return selectCell(next)
    }
  }
  const inRun = !!tabRun && tabRun.sheetId === st.activeSheetId && tabRun.expected.row === a.row && tabRun.expected.col === a.col
  if (dir === 'right' || dir === 'left') {
    const originCol = inRun ? tabRun!.originCol : a.col
    const table = tableAt(sheet, a.row, a.col)
    const hidden = hiddenOf(sheet)
    const wrap = table && tableTabTarget(table, a, dir, { row: hidden.rowHidden, col: hidden.colHidden })
    if (wrap?.append) cmd.appendTableRow(st.workbook, table!.id)
    if (wrap) selectCell(wrap)
    else moveActive(0, dir === 'right' ? 1 : -1)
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

let pendingSelectAll: { state: ReturnType<typeof useDoc.getState> } | null = null
const SELECTING_REGION = 'Selecting region...'
export function selectAll(): void {
  const st = useDoc.getState(), sheet = activeSheet(), sel = st.selection
  const wholeSheet = () => st.setSelection({ active: sel.active, ranges: [{ start: { row: 0, col: 0 }, end: { row: MAX_ROWS - 1, col: MAX_COLS - 1 } }] })
  const cur = sel.ranges[sel.ranges.length - 1]
  // Repeated Ctrl+A while a search is pending, or on a whole-sheet selection, is immediate.
  const pending = pendingSelectAll?.state
  const repeated = pending && pending.workbook === st.workbook && pending.activeSheetId === st.activeSheetId && pending.version === st.version && pending.selection === sel
  if (repeated || (cur?.start.row === 0 && cur.start.col === 0 && cur.end.row === MAX_ROWS - 1 && cur.end.col === MAX_COLS - 1)) {
    pendingSelectAll = null
    if (useUi.getState().status === SELECTING_REGION) useUi.getState().set({ status: null })
    wholeSheet()
    return
  }
  const apply = (region: RangeAddress | null) => {
    const isRegion = region && cur && cur.start.row === region.start.row && cur.start.col === region.start.col && cur.end.row === region.end.row && cur.end.col === region.end.col
    if (region && !isRegion && sel.ranges.length === 1) st.setSelection({ active: sel.active, ranges: [region] })
    else wholeSheet()
  }
  const host = hostFor(st.workbook)
  if (!host && sheet.cells.size < 10_000) { apply(currentRegion(sheet, sel.active)); return }
  const token = { state: st }
  pendingSelectAll = token
  const status = SELECTING_REGION
  useUi.getState().set({ status })
  const stale = () => {
    const now = useDoc.getState()
    return pendingSelectAll !== token || now.workbook !== st.workbook || now.version !== st.version || now.activeSheetId !== st.activeSheetId || now.selection !== sel
  }
  const region$ = host ? host.query<RangeAddress | null>('region', sel.active) : currentRegionAsync(sheet, sel.active, stale)
  void region$.then(region => {
    if (!stale()) apply(region)
  }).catch((error: unknown) => {
    console.error('Region selection failed', error)
  }).finally(() => {
    if (pendingSelectAll === token) {
      pendingSelectAll = null
      if (useUi.getState().status === status) useUi.getState().set({ status: null })
    }
  })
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
