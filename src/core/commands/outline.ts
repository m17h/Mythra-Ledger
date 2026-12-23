/** Outline commands (Data > Outline): group, ungroup, collapse, Auto Outline. */
import { MAX_COLS, type RangeAddress } from '../model/address'
import { groupsFromLevels, MAX_OUTLINE_LEVEL, normalizeGroups, outlineLevels, summaryBefore, summaryLine, isCollapsed } from '../model/outline'
import type { RowColGroup } from '../model/types'
import type { Sheet } from '../model/sheet'
import type { Workbook } from '../model/workbook'
import { tokenize } from '../engine/tokenizer'
import { filteredRowsIn } from './filter'
import type { CmdOpts } from './index'

export type Axis = 'row' | 'col'

const o = (opts?: CmdOpts) => opts?.origin ?? 'user'
const key = (axis: Axis) => (axis === 'row' ? 'rowGroups' : 'colGroups')
const hiddenOf = (sheet: Sheet, axis: Axis) => (axis === 'row' ? sheet.hiddenRows : sheet.hiddenCols)

/** The groups of a sheet, nested, with the collapsed state as it shows. */
export function outlineGroups(sheet: Sheet, axis: Axis): RowColGroup[] {
  return normalizeGroups(sheet.props[key(axis)])
}

/** Store groups and bring the hidden lines of `touched` in line with what is collapsed now. */
function store(wb: Workbook, sheet: Sheet, axis: Axis, groups: RowColGroup[], touched: [number, number][]): void {
  if (JSON.stringify(groups) !== JSON.stringify(sheet.props[key(axis)])) wb.setSheetProp(sheet.id, key(axis), groups)
  const closed = groups.filter((g) => g.collapsed)
  const hidden = hiddenOf(sheet, axis)
  for (const [a, b] of touched) {
    // Rows a filter hides stay hidden when their group opens.
    const filtered = axis === 'row' ? filteredRowsIn(wb, sheet, a, b) : new Set<number>()
    for (let i = a; i <= b; i++) {
      const want = filtered.has(i) || closed.some((g) => i >= g.start && i <= g.end)
      if (hidden.has(i) !== want) axis === 'row' ? wb.setRowHidden(sheet.id, i, want) : wb.setColHidden(sheet.id, i, want)
    }
  }
}

/** New levels, keeping groups collapsed where they still exist; lines whose collapsed group went away show again. */
export function setOutlineLevels(wb: Workbook, sheet: Sheet, axis: Axis, levels: Map<number, number>): void {
  const old = outlineGroups(sheet, axis).filter((g) => isCollapsed(g, hiddenOf(sheet, axis)))
  const next = groupsFromLevels(levels, (s, e, l) => old.some((g) => g.level === l && g.start === s && g.end === e))
  const closed = next.filter((g) => g.collapsed)
  store(wb, sheet, axis, next, old.filter((g) => !closed.some((c) => c.start <= g.start && c.end >= g.end)).map((g) => [g.start, g.end]))
}

/** Group lines `from`..`to`: each goes one level deeper (Shift+Alt+Right). */
export function groupLines(wb: Workbook, sheetId: string, axis: Axis, from: number, to: number, opts?: CmdOpts): void {
  const sheet = wb.getSheet(sheetId)!
  const levels = outlineLevels(sheet.props[key(axis)])
  for (let i = from; i <= to; i++) if ((levels.get(i) ?? 0) >= MAX_OUTLINE_LEVEL) throw new Error('An outline can have at most eight levels.')
  if (to - from > 200_000) throw new Error('That is too many lines to group. Select the rows or columns that hold data.')
  wb.transact(opts?.label ?? 'Group', () => {
    for (let i = from; i <= to; i++) levels.set(i, (levels.get(i) ?? 0) + 1)
    setOutlineLevels(wb, sheet, axis, levels)
  }, o(opts))
}

/** Ungroup lines `from`..`to`: each comes one level up (Shift+Alt+Left). Hidden detail shows again. */
export function ungroupLines(wb: Workbook, sheetId: string, axis: Axis, from: number, to: number, opts?: CmdOpts): void {
  const sheet = wb.getSheet(sheetId)!
  const levels = outlineLevels(sheet.props[key(axis)])
  const hit = [...levels.keys()].filter((i) => i >= from && i <= to)
  if (!hit.length) throw new Error('Nothing to ungroup: these lines are not in a group.')
  wb.transact(opts?.label ?? 'Ungroup', () => {
    for (const i of hit) {
      const l = levels.get(i)! - 1
      if (l > 0) levels.set(i, l)
      else levels.delete(i)
    }
    setOutlineLevels(wb, sheet, axis, levels)
  }, o(opts))
}

/** Clear Outline: on the whole sheet, or on the lines of `range` only. Hidden detail shows again. */
export function clearOutline(wb: Workbook, sheetId: string, range?: RangeAddress, opts?: CmdOpts): void {
  const sheet = wb.getSheet(sheetId)!
  if (!sheet.props.rowGroups.length && !sheet.props.colGroups.length) return
  wb.transact(opts?.label ?? 'Clear outline', () => {
    for (const axis of ['row', 'col'] as const) {
      if (!sheet.props[key(axis)].length) continue
      const levels = outlineLevels(sheet.props[key(axis)])
      for (const i of [...levels.keys()]) if (!range || (i >= range.start[axis] && i <= range.end[axis])) levels.delete(i)
      setOutlineLevels(wb, sheet, axis, levels)
    }
  }, o(opts))
}

/** Collapse or expand one group (its +/- button). */
export function setGroupCollapsed(wb: Workbook, sheetId: string, axis: Axis, group: Pick<RowColGroup, 'start' | 'end' | 'level'>, collapsed: boolean, opts?: CmdOpts): void {
  collapseGroups(wb, sheetId, axis, (g) => (g.level === group.level && g.start === group.start && g.end === group.end ? collapsed : undefined), opts, collapsed)
}

function collapseGroups(wb: Workbook, sheetId: string, axis: Axis, decide: (g: RowColGroup) => boolean | undefined, opts: CmdOpts | undefined, hiding: boolean): void {
  const sheet = wb.getSheet(sheetId)!
  wb.transact(opts?.label ?? (hiding ? 'Hide detail' : 'Show detail'), () => {
    const hidden = hiddenOf(sheet, axis)
    const touched: [number, number][] = []
    const next = outlineGroups(sheet, axis).map((g) => {
      const now = isCollapsed(g, hidden)
      const want = decide(g) ?? now
      if (want !== now) touched.push([g.start, g.end])
      const { collapsed: _c, ...rest } = g
      return want ? { ...rest, collapsed: true } : rest
    })
    if (touched.length) store(wb, sheet, axis, next, touched)
  }, o(opts))
}

/** The numbered level buttons: show everything up to `level` (1 = summaries only). */
export function showOutlineLevel(wb: Workbook, sheetId: string, axis: Axis, level: number, opts?: CmdOpts): void {
  collapseGroups(wb, sheetId, axis, (g) => g.level >= level, { label: 'Outline level', ...opts }, false)
}

/** Groups Show / Hide Detail acts on for lines `from`..`to`: those whose summary line is there, else the innermost ones around. */
function detailGroups(sheet: Sheet, axis: Axis, from: number, to: number, collapsed: boolean): RowColGroup[] {
  const before = summaryBefore(sheet.props, axis)
  const hidden = hiddenOf(sheet, axis)
  const all = outlineGroups(sheet, axis).filter((g) => isCollapsed(g, hidden) === collapsed)
  const bySummary = all.filter((g) => {
    const s = summaryLine(g, before)
    return s >= from && s <= to
  })
  if (bySummary.length) return bySummary
  const inside = all.filter((g) => g.start <= to && g.end >= from)
  const deepest = Math.max(0, ...inside.map((g) => g.level))
  return inside.filter((g) => g.level === deepest)
}

/** Can Show Detail (collapsed = true) or Hide Detail (false) do something for this range? */
export function hasDetail(sheet: Sheet, range: RangeAddress, collapsed: boolean): boolean {
  return (['row', 'col'] as const).some((axis) => sheet.props[key(axis)].length > 0 && detailGroups(sheet, axis, range.start[axis], range.end[axis], collapsed).length > 0)
}

/** Show Detail / Hide Detail for the selected cells. */
export function setDetail(wb: Workbook, sheetId: string, range: RangeAddress, show: boolean, opts?: CmdOpts): void {
  const sheet = wb.getSheet(sheetId)!
  for (const axis of ['row', 'col'] as const) {
    if (!sheet.props[key(axis)].length) continue
    const groups = detailGroups(sheet, axis, range.start[axis], range.end[axis], show)
    if (!groups.length) continue
    const same = (g: RowColGroup) => groups.some((x) => x.level === g.level && x.start === g.start && x.end === g.end)
    return collapseGroups(wb, sheetId, axis, (g) => (same(g) ? !show : undefined), opts, !show)
  }
  throw new Error(show ? 'Select a cell in the summary row or column of a collapsed group.' : 'Select a cell in a group, or in its summary row or column.')
}

export interface OutlineSettings {
  summaryAbove?: boolean
  summaryLeft?: boolean
}

/** Where summary rows and columns are (the Outline dialog). */
export function setOutlineSettings(wb: Workbook, sheetId: string, s: OutlineSettings, opts?: CmdOpts): void {
  wb.transact(opts?.label ?? 'Outline settings', () => {
    if (s.summaryAbove !== undefined) wb.setSheetProp(sheetId, 'summaryAbove', s.summaryAbove || undefined)
    if (s.summaryLeft !== undefined) wb.setSheetProp(sheetId, 'summaryLeft', s.summaryLeft || undefined)
  }, o(opts))
}

/**
 * Auto Outline: a line whose formulas total a block of lines right before it (or right after it)
 * summarises them. Totals of totals make the outer levels.
 */
export function autoOutline(wb: Workbook, sheetId: string, range?: RangeAddress, opts?: CmdOpts): void {
  const sheet = wb.getSheet(sheetId)!
  wb.transact(opts?.label ?? 'Auto outline', () => {
    const area = range && (range.start.row !== range.end.row || range.start.col !== range.end.col) ? range : undefined
    // per axis: summary line -> span of the lines its formulas read, and on which side
    const spans = { row: new Map<number, [number, number]>(), col: new Map<number, [number, number]>() }
    sheet.cells.forEach((cell, k) => {
      if (cell.formula === undefined) return
      const at = { row: Math.floor(k / MAX_COLS), col: k % MAX_COLS }
      if (area && (at.row < area.start.row || at.row > area.end.row || at.col < area.start.col || at.col > area.end.col)) return
      const refs = tokenize(cell.formula).flatMap((t) => (t.type === 'ref' && t.ref && t.ref.kind !== 'error' ? [t.ref] : []))
      if (!refs.length || refs.some((r) => r.sheet !== undefined || r.kind === 'rows' || r.kind === 'cols')) return
      const r1 = Math.min(...refs.map((r) => r.r1)), r2 = Math.max(...refs.map((r) => r.r2))
      const c1 = Math.min(...refs.map((r) => r.c1)), c2 = Math.max(...refs.map((r) => r.c2))
      const note = (axis: Axis, line: number, a: number, b: number) => {
        // several lines, all on one side
        if (a === b || (line >= a && line <= b)) return
        const cur = spans[axis].get(line)
        if (cur && cur[0] > line !== a > line) return
        spans[axis].set(line, cur ? [Math.min(cur[0], a), Math.max(cur[1], b)] : [a, b])
      }
      if (c1 === at.col && c2 === at.col) note('row', at.row, r1, r2)
      else if (r1 === at.row && r2 === at.row) note('col', at.col, c1, c2)
    })
    let made = 0
    for (const axis of ['row', 'col'] as const) {
      const map = spans[axis]
      if (!map.size) continue
      const before = [...map].filter(([line, [a]]) => a > line).length > map.size / 2
      const levels = outlineLevels(area ? sheet.props[key(axis)].filter((g) => g.end < area.start[axis] || g.start > area.end[axis]) : [])
      const lines = [...map.keys()].filter((l) => map.get(l)![0] > l === before).sort((a, b) => (before ? b - a : a - b))
      for (const line of lines) {
        let [a, b] = map.get(line)!
        // the block starts where the first summary it reads starts, and must reach this line
        if (before) {
          const inner = map.get(b)
          if (inner && inner[0] > b) b = inner[1]
          if (a !== line + 1) continue
        } else {
          const inner = map.get(a)
          if (inner && inner[1] < a) a = inner[0]
          if (b !== line - 1) continue
        }
        map.set(line, [a, b])
        made++
        for (let i = a; i <= b; i++) levels.set(i, Math.min(MAX_OUTLINE_LEVEL, (levels.get(i) ?? 0) + 1))
      }
      setOutlineLevels(wb, sheet, axis, levels)
      const prop = axis === 'row' ? 'summaryAbove' : 'summaryLeft'
      if (!!sheet.props[prop] !== before) wb.setSheetProp(sheetId, prop, before || undefined)
    }
    if (!made) throw new Error('Cannot create an outline: no formulas here total the rows above them or the columns beside them.')
  }, o(opts))
}
