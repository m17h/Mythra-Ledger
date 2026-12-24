/** Home > Find & Select > Go To Special: the cells of a kind, as ranges. Read-only. */
import { cellKey, MAX_COLS, MAX_ROWS, rangesIntersect, type CellAddress, type RangeAddress } from '../model/address'
import { countText } from '../format'
import { currentRegion } from '../model/region'
import { isError, type Cell, type CellValue, type DataValidation } from '../model/types'
import type { Sheet } from '../model/sheet'
import { objectTree } from '../shapes/place'
import type { Workbook } from '../model/workbook'
import { getEngine } from '../engine'
import { isFormulaHidden, protectionOf } from '../model/protection'
import { CellSet } from './cellSet'

export type GoToKind =
  | 'notes' | 'constants' | 'formulas' | 'blanks' | 'currentRegion' | 'currentArray' | 'objects'
  | 'rowDifferences' | 'columnDifferences' | 'precedents' | 'dependents' | 'lastCell' | 'visible'
  | 'conditionalFormats' | 'validation'

export interface GoToTypes {
  numbers?: boolean
  text?: boolean
  logicals?: boolean
  errors?: boolean
}

export interface GoToSpecialArg {
  kind: GoToKind
  /** Constants and formulas: the result types to include (default all). */
  types?: GoToTypes
  /** Precedents / dependents: every level instead of the direct ones. */
  allLevels?: boolean
  /** Conditional formats / validation: only cells with the same one as the active cell. */
  same?: boolean
}

export interface GoToResult {
  ranges: RangeAddress[]
  /** Ids of the drawing objects found, back to front, for kind 'objects'. */
  objects?: string[]
  /** Nothing to select: what to tell the user. */
  message?: string
}

export const NO_CELLS = 'No cells were found.'
/** More separate areas than this cannot be selected at once. */
export const MAX_AREAS = 30_000

const one = (c: CellAddress): RangeAddress => ({ start: { row: c.row, col: c.col }, end: { row: c.row, col: c.col } })
const intersect = (a: RangeAddress, b: RangeAddress): RangeAddress | null =>
  rangesIntersect(a, b)
    ? { start: { row: Math.max(a.start.row, b.start.row), col: Math.max(a.start.col, b.start.col) }, end: { row: Math.min(a.end.row, b.end.row), col: Math.min(a.end.col, b.end.col) } }
    : null
const isSingle = (r: RangeAddress) => r.start.row === r.end.row && r.start.col === r.end.col

/** One selected cell (or one merged cell) means the whole sheet, as in Excel. */
function scopeOf(sheet: Sheet, ranges: RangeAddress[]): RangeAddress[] | null {
  if (ranges.length !== 1) return ranges
  const r = ranges[0]
  const m = sheet.mergeAt(r.start.row, r.start.col)
  return isSingle(r) || (m && m.start.row === r.start.row && m.end.row === r.end.row && m.start.col === r.start.col && m.end.col === r.end.col) ? null : ranges
}

function wantsType(v: CellValue, t: Required<GoToTypes>): boolean {
  if (typeof v === 'number') return t.numbers
  if (typeof v === 'string') return t.text
  if (typeof v === 'boolean') return t.logicals
  if (isError(v)) return v.picture ? t.text : t.errors
  return t.text // a formula whose result is empty
}

export function goToSpecial(wb: Workbook, sheet: Sheet, active: CellAddress, selection: RangeAddress[], arg: GoToSpecialArg): GoToResult {
  const used = sheet.usedRange()
  const scope = scopeOf(sheet, selection)
  /** The part of the sheet to search, limited to its used cells. */
  const search = (): RangeAddress[] => (!used ? [] : !scope ? [used] : scope.flatMap((r) => intersect(r, used) ?? []))
  const found = (set: CellSet): GoToResult => {
    const ranges = set.ranges(MAX_AREAS)
    if (!ranges) return { ranges: [], message: `The selection has more than ${countText(MAX_AREAS)} separate areas. Select a smaller range and try again.` }
    return ranges.length ? { ranges } : { ranges, message: NO_CELLS }
  }
  /** Cells for which `want` holds; runs of rows are collected as they come. */
  const scan = (want: (row: number, col: number, c: Cell) => boolean): CellSet => {
    const set = new CellSet()
    for (const r of search()) for (let col = r.start.col; col <= r.end.col; col++) {
      let from = -1, to = -2
      const flush = () => { if (from >= 0) set.add({ start: { row: from, col }, end: { row: to, col } }) }
      sheet.cells.forEachInColumn(col, (row, c) => {
        if (!want(row, col, c)) return
        if (row === to + 1) to = row
        else {
          flush()
          from = to = row
        }
      }, r.start.row, r.end.row)
      flush()
    }
    return set
  }

  switch (arg.kind) {
    case 'constants':
    case 'formulas': {
      const t = { numbers: true, text: true, logicals: true, errors: true, ...arg.types }
      const formulas = arg.kind === 'formulas'
      return found(scan((_r, _c, c) => (formulas ? c.formula !== undefined : c.formula === undefined && c.value !== null && !c.spillParent) && wantsType(c.value, t)))
    }
    case 'blanks': return found(blanks(sheet, search()))
    case 'notes': {
      const set = new CellSet()
      const inScope = (row: number, col: number) => !scope || scope.some((r) => row >= r.start.row && row <= r.end.row && col >= r.start.col && col <= r.end.col)
      for (const k of [...sheet.comments.keys()].sort((a, b) => a - b)) {
        const row = Math.floor(k / MAX_COLS), col = k % MAX_COLS
        if (inScope(row, col)) set.add(one({ row, col }))
      }
      return found(set)
    }
    case 'currentRegion': return { ranges: [currentRegion(sheet, active) ?? one(active)] }
    case 'currentArray': {
      const r = arrayAt(wb, sheet, active)
      return r ? { ranges: [r] } : { ranges: [], message: NO_CELLS }
    }
    case 'objects': {
      const objects = objectTree(sheet.props).filter((n) => !n.ref.obj.hidden).map((n) => n.ref.obj.id)
      return objects.length ? { ranges: [], objects } : { ranges: [], message: 'No objects were found.' }
    }
    case 'lastCell': return { ranges: [one(used ? used.end : { row: 0, col: 0 })] }
    case 'visible': return visibleCells(sheet, scope ?? (used ? [used] : [one(active)]), found)
    case 'rowDifferences':
    case 'columnDifferences': return found(differences(wb, sheet, active, selection, arg.kind === 'rowDifferences'))
    case 'conditionalFormats': {
      const at = one(active)
      const list = sheet.props.conditionalFormats.filter((cf) => !arg.same || cf.ranges.some((r) => rangesIntersect(r, at)))
      return found(unionOf(list.flatMap((cf) => cf.ranges), scope))
    }
    case 'validation': {
      const at = one(active)
      const own = sheet.props.dataValidations.find((dv) => dv.ranges.some((r) => rangesIntersect(r, at)))
      const same = (dv: DataValidation) => !!own && (dv === own || settings(dv) === settings(own))
      return found(unionOf(sheet.props.dataValidations.filter((dv) => (arg.same ? same(dv) : dv.type !== 'any' || !!dv.prompt)).flatMap((dv) => dv.ranges), scope))
    }
    case 'precedents':
    case 'dependents': return related(wb, sheet, selection, arg.kind, !!arg.allLevels, found)
  }
}

const settings = ({ id: _id, ranges: _r, ...rest }: DataValidation) => JSON.stringify(rest)

function unionOf(ranges: RangeAddress[], scope: RangeAddress[] | null): CellSet {
  const set = new CellSet()
  for (const r of ranges) for (const x of scope ? scope.flatMap((s) => intersect(r, s) ?? []) : [r]) set.add(x)
  return set
}

function blanks(sheet: Sheet, scope: RangeAddress[]): CellSet {
  const set = new CellSet()
  /** Cells a merge covers are not blank cells of their own. */
  const covered = new Map<number, [number, number][]>()
  for (const m of sheet.props.merges) {
    if (!scope.some((r) => rangesIntersect(r, m))) continue
    for (let c = m.start.col; c <= m.end.col; c++) {
      const list = covered.get(c) ?? []
      list.push([m.start.row + (c === m.start.col ? 1 : 0), m.end.row])
      covered.set(c, list)
    }
  }
  for (const r of scope) for (let col = r.start.col; col <= r.end.col; col++) {
    const taken = (covered.get(col) ?? []).filter(([a, b]) => a <= b).sort((a, b) => a[0] - b[0])
    let at = r.start.row, ti = 0
    const gap = (end: number) => { if (end >= at) set.add({ start: { row: at, col }, end: { row: end, col } }) }
    /** Handle merged stretches that start before `row`. */
    const merges = (row: number) => {
      while (ti < taken.length && taken[ti][0] < row) {
        const [a, b] = taken[ti++]
        if (b < at) continue
        gap(a - 1)
        at = Math.max(at, b + 1)
      }
    }
    sheet.cells.forEachInColumn(col, (row, c) => {
      if (c.value === null && c.formula === undefined) return
      merges(row)
      gap(row - 1)
      at = Math.max(at, row + 1)
    }, r.start.row, r.end.row)
    merges(r.end.row + 1)
    gap(r.end.row)
  }
  return set
}

function visibleCells(sheet: Sheet, scope: RangeAddress[], found: (s: CellSet) => GoToResult): GoToResult {
  const runs = (from: number, to: number, hidden: Iterable<number> & { has(i: number): boolean; size: number }): [number, number][] => {
    const gone = [...hidden].filter((i) => i >= from && i <= to).sort((a, b) => a - b)
    const out: [number, number][] = []
    let at = from
    for (const h of gone) {
      if (h > at) out.push([at, h - 1])
      at = h + 1
    }
    if (at <= to) out.push([at, to])
    return out
  }
  if (scope.length === 1) {
    const r = scope[0]
    const cols = runs(r.start.col, r.end.col, sheet.hiddenCols)
    const rows = runs(r.start.row, r.end.row, sheet.hiddenRows)
    if (cols.length * rows.length <= MAX_AREAS) {
      const ranges = rows.flatMap(([r1, r2]) => cols.map(([c1, c2]) => ({ start: { row: r1, col: c1 }, end: { row: r2, col: c2 } })))
      return ranges.length ? { ranges } : { ranges, message: NO_CELLS }
    }
  }
  const set = new CellSet()
  for (const r of scope) for (const [c1, c2] of runs(r.start.col, r.end.col, sheet.hiddenCols)) for (const [r1, r2] of runs(r.start.row, r.end.row, sheet.hiddenRows)) set.add({ start: { row: r1, col: c1 }, end: { row: r2, col: c2 } })
  return found(set)
}

/** The legacy array or spilled range the active cell belongs to. */
function arrayAt(wb: Workbook, sheet: Sheet, at: CellAddress): RangeAddress | null {
  const cell = sheet.cells.peek(cellKey(at.row, at.col))
  if (cell?.arrayRange) return structuredClone(cell.arrayRange)
  const engine = getEngine(wb)
  if (!engine) return null
  const own = engine.getSpillRange(sheet.id, at.row, at.col)
  if (own) return own
  const parent = cell?.spillParent
  return parent ? engine.getSpillRange(sheet.id, parent.row, parent.col) : null
}

/**
 * Cells that differ from the one in the active cell's column (or row): formulas are the same when
 * they are relatively the same, text without regard to case.
 */
function differences(wb: Workbook, sheet: Sheet, active: CellAddress, selection: RangeAddress[], byRow: boolean): CellSet {
  const set = new CellSet()
  const used = sheet.usedRange()
  if (!used) return set
  const engine = wb.engine
  const content = (row: number, col: number): string | null => {
    const c = sheet.cells.peek(cellKey(row, col))
    if (!c || (c.formula === undefined && c.value === null)) return null
    if (c.formula !== undefined) return '=' + (engine ? engine.translateFormula(c.formula, { row, col }, active) : c.formula)
    return typeof c.value === 'string' ? 't' + c.value.toLowerCase() : typeof c.value + JSON.stringify(c.value)
  }
  for (const s of selection) {
    const r = intersect(s, { start: { row: 0, col: 0 }, end: used.end })
    if (!r) continue
    const base = new Map<number, string | null>()
    const at = (line: number) => {
      if (!base.has(line)) base.set(line, byRow ? content(line, active.col) : content(active.row, line))
      return base.get(line)!
    }
    for (let col = r.start.col; col <= r.end.col; col++) for (let row = r.start.row; row <= r.end.row; row++) {
      if (byRow ? col === active.col : row === active.row) continue
      if (content(row, col) !== at(byRow ? row : col)) set.add(one({ row, col }))
    }
  }
  return set
}

/** Precedents / dependents on this sheet, as Excel selects them. */
function related(wb: Workbook, sheet: Sheet, selection: RangeAddress[], kind: 'precedents' | 'dependents', all: boolean, found: (s: CellSet) => GoToResult): GoToResult {
  const engine = getEngine(wb)
  const set = new CellSet()
  if (!engine) return found(set)
  const used = sheet.usedRange() ?? one({ row: 0, col: 0 })
  const guarded = protectionOf(sheet), tells = (r: RangeAddress) => !guarded || ![...sheet.cellsInRange(r)].some(([a, c]) => c.formula !== undefined && isFormulaHidden(wb, sheet, a.row, a.col))
  const step = (r: RangeAddress) => (kind === 'precedents' ? engine.getRangePrecedents(sheet.id, r) : engine.getRangeDependents(sheet.id, r, all))
  // Precedents may be blank cells outside the used area; whole columns are cut to the used rows.
  const clip = (r: RangeAddress): RangeAddress => ({
    start: r.start,
    end: { row: r.end.row === MAX_ROWS - 1 ? Math.max(r.start.row, used.end.row) : r.end.row, col: r.end.col === MAX_COLS - 1 ? Math.max(r.start.col, used.end.col) : r.end.col }
  })
  let front = selection
  while (front.length) {
    const next: RangeAddress[] = []
    for (const r of front) for (const p of kind === 'dependents' || tells(r) ? step(r) : []) if (p.sheetId === sheet.id && (kind === 'precedents' || tells(p.range))) next.push(...set.add(clip(p.range)))
    if (!all) break
    front = next
  }
  return found(set)
}
