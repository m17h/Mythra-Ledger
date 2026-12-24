/**
 * Insert / delete cells on part of the sheet's lines: everything at or after `at` within the lines
 * `from`..`to` of the other axis moves, the rest of the sheet stays. This is how table rows and
 * columns are inserted and deleted (Excel never moves what stands beside the table). References
 * follow with insert / delete semantics (StructuralChange 'shiftCells').
 */
import { cellKey, MAX_COLS, MAX_ROWS, rangesIntersect, type CellAddress, type RangeAddress } from '../model/address'
import type { CellData, StructuralChange, TableDef } from '../model/types'
import type { Sheet } from '../model/sheet'
import type { Workbook } from '../model/workbook'
import type { PivotDef } from '../pivot/types'
import { trackPivotColumns } from '../pivot/kept'
import { adjustAllFormulas, adjustRangeForBand, type CmdOpts } from './index'
import { assertWholeArrays } from './arrays'
import { shiftSparklineLocations } from './sparklines'
import { setIgnoredErrors, setProtectedRanges } from './sheetState'
import { movedScenarios } from './scenarios'
import { shiftObjects } from './objects'
import { cornersNow, sheetAxes, shiftAnchor } from '../shapes/place'

export const TABLE_SHIFT_ERROR = 'This operation is not allowed. The operation is attempting to shift cells in a table on your worksheet.'

export interface CellShift {
  axis: 'row' | 'col'
  at: number
  count: number
  insert: boolean
  /** Lines of the other axis that move, inclusive. */
  from: number
  to: number
}

const block = (s: CellShift, first: number, last: number): RangeAddress =>
  s.axis === 'row' ? { start: { row: first, col: s.from }, end: { row: last, col: s.to } } : { start: { row: s.from, col: first }, end: { row: s.to, col: last } }

const cross = (axis: 'row' | 'col') => (axis === 'row' ? 'col' : 'row')

/** The range after the shift: one lying across the moved lines is split, each part keeps its cells. */
export function shiftRange(r: RangeAddress, s: CellShift): RangeAddress[] {
  const x = cross(s.axis)
  if (r.end[x] < s.from || r.start[x] > s.to || r.end[s.axis] < s.at) return [r]
  const out: RangeAddress[] = []
  const part = (a: number, b: number): RangeAddress => ({ start: { ...r.start, [x]: a }, end: { ...r.end, [x]: b } })
  if (r.start[x] < s.from) out.push(part(r.start[x], s.from - 1))
  const mid = adjustRangeForBand(part(Math.max(r.start[x], s.from), Math.min(r.end[x], s.to)), s.axis, s.at, s.count, s.insert)
  if (mid) out.push(mid)
  if (r.end[x] > s.to) out.push(part(s.to + 1, r.end[x]))
  return out
}

const within = (r: RangeAddress, s: CellShift) => r.start[cross(s.axis)] >= s.from && r.end[cross(s.axis)] <= s.to
const touched = (r: RangeAddress, s: CellShift) => r.end[cross(s.axis)] >= s.from && r.start[cross(s.axis)] <= s.to && r.end[s.axis] >= s.at

/**
 * Throws when the shift would tear something apart. `own`: the table being resized by the caller (its
 * geometry is the caller's business).
 */
export function assertCanShift(sheet: Sheet, s: CellShift, own?: TableDef): void {
  const x = cross(s.axis)
  for (const t of sheet.props.tables) if (t.id !== own?.id && touched(t.range, s) && !(within(t.range, s) && t.range.start[s.axis] >= s.at + (s.insert ? 0 : s.count))) throw new Error(TABLE_SHIFT_ERROR)
  for (const p of sheet.props.pivots ?? []) if (p.output && touched(p.output, s)) throw new Error('This operation is not allowed. It would shift cells in a PivotTable on your worksheet.')
  for (const m of sheet.props.merges) if (touched(m, s) && !within(m, s)) throw new Error('This would split merged cells. Unmerge them first.')
  const max = s.axis === 'row' ? MAX_ROWS : MAX_COLS
  const used = sheet.cells.bounds()
  assertWholeArrays(sheet, block(s, s.at, max - 1))
  if (s.insert && used && used.end[s.axis] + s.count >= max && used.end[x] >= s.from && used.start[x] <= s.to)
    for (const [,] of sheet.cellsInRange(block(s, max - s.count, max - 1))) throw new Error('Cannot insert cells: that would push non-empty cells off the end of the sheet.')
}

/** Shift cells (see the file header). Runs inside the caller's transaction and does not move `own`. */
export function shiftCells(wb: Workbook, sheetId: string, s: CellShift, own?: TableDef, opts?: CmdOpts): void {
  const sheet = wb.getSheet(sheetId)!
  if (s.count <= 0) return
  assertCanShift(sheet, s, own)
  const axis = s.axis
  const x = cross(axis)
  const d = s.insert ? s.count : -s.count
  wb.transact(opts?.label ?? (s.insert ? 'Insert cells' : 'Delete cells'), () => {
    trackPivotColumns(wb, sheetId, axis, s.at, s.count, s.insert, block(s, 0, 0))
    const max = axis === 'row' ? MAX_ROWS : MAX_COLS
    const area = block(s, s.at, max - 1)
    const inArea = (key: number) => {
      const row = Math.floor(key / MAX_COLS)
      const col = key % MAX_COLS
      return row >= area.start.row && row <= area.end.row && col >= area.start.col && col <= area.end.col
    }
    const dest = (a: CellAddress): CellAddress | null => {
      if (!s.insert && a[axis] < s.at + s.count) return null
      return { ...a, [axis]: a[axis] + d } as CellAddress
    }
    // Cells: take everything off, then put it back at its new place.
    const moved: [CellAddress, CellData][] = []
    for (const [a, c] of sheet.cellsInRange(area)) {
      const data: CellData = { value: c.formula !== undefined || c.spillParent ? null : c.value }
      if (c.formula !== undefined) data.formula = c.formula
      if (c.styleId) data.styleId = c.styleId
      if (c.arrayRange) data.arrayRange = { start: { ...c.arrayRange.start, [axis]: c.arrayRange.start[axis] + d }, end: { ...c.arrayRange.end, [axis]: c.arrayRange.end[axis] + d } } as RangeAddress
      moved.push([{ ...a }, data])
    }
    const next = new Map<number, [CellAddress, CellData]>()
    for (const [a, data] of moved) {
      const to = dest(a)
      if (to) next.set(cellKey(to.row, to.col), [to, data])
    }
    for (const [a] of moved) if (!next.has(cellKey(a.row, a.col))) wb.setCell(sheetId, a.row, a.col, undefined)
    for (const [to, data] of next.values()) wb.setCell(sheetId, to.row, to.col, data)
    // Notes and links travel with their cells.
    const comments = [...sheet.comments].filter(([k]) => inArea(k))
    const links = [...sheet.hyperlinks].filter(([k]) => inArea(k))
    const at = (k: number): CellAddress => ({ row: Math.floor(k / MAX_COLS), col: k % MAX_COLS })
    for (const [k] of comments) wb.setComment(sheetId, at(k).row, at(k).col, undefined)
    for (const [k] of links) wb.setHyperlink(sheetId, at(k).row, at(k).col, undefined)
    for (const [k, v] of comments) {
      const to = dest(at(k))
      if (to) wb.setComment(sheetId, to.row, to.col, v)
    }
    for (const [k, v] of links) {
      const to = dest(at(k))
      if (to) wb.setHyperlink(sheetId, to.row, to.col, v)
    }
    // Inserted cells look like the line before them (Excel), or the one after when there is none.
    if (s.insert) {
      const src = s.at > 0 ? s.at - 1 : s.at + s.count
      for (const [a, c] of [...sheet.cellsInRange(block(s, src, src))]) {
        if (c.styleId) for (let i = 0; i < s.count; i++) {
          const to = { ...a, [axis]: s.at + i } as CellAddress
          wb.setCell(sheetId, to.row, to.col, { value: null, styleId: c.styleId })
        }
      }
    }
    // Ranges on the sheet.
    const p = sheet.props
    const set = (list: RangeAddress[]) => list.flatMap((r) => shiftRange(r, s))
    if (p.merges.some((m) => touched(m, s))) wb.setSheetProp(sheetId, 'merges', set(p.merges).filter((m) => m.start.row !== m.end.row || m.start.col !== m.end.col))
    if (p.conditionalFormats.some((cf) => cf.ranges.some((r) => touched(r, s))))
      wb.setSheetProp(sheetId, 'conditionalFormats', p.conditionalFormats.map((cf) => ({ ...cf, ranges: set(cf.ranges) })).filter((cf) => cf.ranges.length))
    if (p.dataValidations.some((dv) => dv.ranges.some((r) => touched(r, s))))
      wb.setSheetProp(sheetId, 'dataValidations', p.dataValidations.map((dv) => ({ ...dv, ranges: set(dv.ranges) })).filter((dv) => dv.ranges.length))
    if (p.tables.some((t) => t.id !== own?.id && touched(t.range, s)))
      wb.setSheetProp(sheetId, 'tables', p.tables.map((t) => (t.id !== own?.id && touched(t.range, s) ? { ...t, range: adjustRangeForBand(t.range, axis, s.at, s.count, s.insert)! } : t)))
    const af = p.autoFilter
    if (af && touched(af.range, s) && within(af.range, s) && axis === 'row') {
      const range = adjustRangeForBand(af.range, axis, s.at, s.count, s.insert)
      wb.setSheetProp(sheetId, 'autoFilter', range ? { ...af, range } : undefined)
    }
    if (p.ignoredErrors?.some((e) => e.ranges.some((r) => touched(r, s)))) setIgnoredErrors(wb, sheetId, p.ignoredErrors.map((e) => ({ ...e, ranges: set(e.ranges) })))
    if (p.watches?.some((w) => touched({ start: w, end: w }, s))) {
      const left = p.watches.flatMap((w) => shiftRange({ start: w, end: w }, s).map((r) => r.start))
      wb.setSheetProp(sheetId, 'watches', left.length ? left : undefined)
    }
    if (p.protectedRanges?.some((e) => e.ranges.some((r) => touched(r, s)))) setProtectedRanges(wb, sheetId, p.protectedRanges.map((e) => ({ ...e, ranges: set(e.ranges) })))
    if (p.scenarios?.some((x) => x.cells.some((c) => touched({ start: c, end: c }, s)))) {
      wb.setSheetProp(sheetId, 'scenarios', movedScenarios(p.scenarios, (c) => shiftRange({ start: { row: c.row, col: c.col }, end: { row: c.row, col: c.col } }, s)[0]?.start ?? null))
    }
    if (p.sparklines?.length) {
      // only the sparklines on the moved lines
      const groups = p.sparklines.map((g) => {
        const on = g.sparklines.filter((sp) => sp.location[x] >= s.from && sp.location[x] <= s.to)
        if (!on.length) return g
        const [m] = shiftSparklineLocations([{ ...g, sparklines: on }], axis, s.at, s.count, s.insert)
        return { ...g, sparklines: [...g.sparklines.filter((sp) => !on.includes(sp)), ...(m?.sparklines ?? [])] }
      }).filter((g) => g.sparklines.length)
      if (JSON.stringify(groups) !== JSON.stringify(p.sparklines)) wb.setSheetProp(sheetId, 'sparklines', groups)
    }
    // Objects lying on the moved lines go along; what reaches beyond them stays.
    if (p.charts.length || p.images.length || p.shapes?.length) {
      const axes = sheetAxes(sheet), edge = x === 'col' ? 'dx' : 'dy'
      shiftObjects(wb, sheetId, (o) => {
        if (o.anchor.at) return o.anchor
        const { from, to } = cornersNow(o.anchor, axes), end = to[x] - (to[edge] ? 0 : 1)
        return from[x] < s.from || end > s.to ? o.anchor : shiftAnchor(o.anchor, axis, s.at, s.count, s.insert)
      })
    }
    const change: StructuralChange = { kind: 'shiftCells', sheetId, axis, at: s.at, count: s.count, insert: s.insert, from: s.from, to: s.to }
    wb.noteStructural(change)
    adjustAllFormulas(wb, change)
    adjustPivotSources(wb, sheetId, s)
  }, opts?.origin ?? 'user')
}

/** A pivot source on the moved lines follows its cells (tables and names do that themselves). */
function adjustPivotSources(wb: Workbook, sheetId: string, s: CellShift): void {
  const moves = ({ source: x }: PivotDef) => x.sheetId === sheetId && !x.broken && x.table === undefined && x.name === undefined && touched(x.range, s) && within(x.range, s)
  for (const sheet of wb.sheets) {
    const list = sheet.props.pivots
    if (!list?.some(moves)) continue
    wb.setSheetProp(sheet.id, 'pivots', list.map((p) => {
      if (!moves(p)) return p
      const range = adjustRangeForBand(p.source.range, s.axis, s.at, s.count, s.insert)
      return range ? { ...p, source: { ...p.source, range } } : { ...p, source: { ...p.source, broken: true } }
    }))
  }
}

/** Is any cell with content inside `r`? Used to decide between using free cells and shifting. */
export function hasContent(sheet: Sheet, r: RangeAddress, except?: RangeAddress): boolean {
  for (const [a, c] of sheet.cellsInRange(r)) {
    if (c.value === null && c.formula === undefined) continue
    if (except && a.row >= except.start.row && a.row <= except.end.row && a.col >= except.start.col && a.col <= except.end.col) continue
    return true
  }
  return sheet.props.tables.some((t) => rangesIntersect(t.range, r))
}
