/**
 * Undoable sparkline commands (Insert › Sparklines, Sparkline tab) and the structural
 * adjustment helpers used when rows/columns are inserted or deleted.
 */
import { cellKey, formatAddress, parseSheetRange, quoteSheetName, type RangeAddress } from '../model/address'
import { newId, type Workbook } from '../model/workbook'
import type { Sheet } from '../model/sheet'
import type { SparklineGroup, SparklineType } from '../model/types'
import type { CmdOpts } from './index'

const origin = (opts?: CmdOpts) => opts?.origin ?? 'user'

export const SPARKLINE_DEFAULTS: Record<SparklineType, Partial<SparklineGroup>> = {
  line: { color: '#376092', negativeColor: '#D00000', markerColor: '#D00000', highColor: '#D00000', lowColor: '#D00000', firstColor: '#D00000', lastColor: '#D00000', lineWeight: 0.75 },
  column: { color: '#376092', negativeColor: '#D00000', markerColor: '#D00000', highColor: '#D00000', lowColor: '#D00000', firstColor: '#D00000', lastColor: '#D00000' },
  winLoss: { color: '#376092', negativeColor: '#D00000', markerColor: '#D00000', highColor: '#D00000', lowColor: '#D00000', firstColor: '#D00000', lastColor: '#D00000', negativePoints: true }
}

export function sheetSparklines(sheet: Sheet): SparklineGroup[] {
  return sheet.props.sparklines ?? []
}

/** Sparkline (and its group) drawn in a cell. */
export function sparklineAt(sheet: Sheet, row: number, col: number): { group: SparklineGroup; index: number } | null {
  for (const group of sheetSparklines(sheet)) {
    const index = group.sparklines.findIndex((s) => s.location.row === row && s.location.col === col)
    if (index >= 0) return { group, index }
  }
  return null
}

function refText(sheetName: string, r: RangeAddress): string {
  const a = formatAddress(r.start)
  const b = formatAddress(r.end)
  return `${quoteSheetName(sheetName)}!${a === b ? a : `${a}:${b}`}`
}

/**
 * Split a data range into one source per location cell, like Excel's Create Sparklines dialog.
 * Throws with Excel's wording when the shapes don't match.
 */
export function splitSparklineSources(dataSheet: string, data: RangeAddress, location: RangeAddress): { location: { row: number; col: number }; source: string }[] {
  const lr = location.end.row - location.start.row + 1
  const lc = location.end.col - location.start.col + 1
  if (lr > 1 && lc > 1) throw new Error('Location reference is not valid because the cells are not all in the same column or same row. Select cells that are all in a single row or single column.')
  const n = lr * lc
  const dr = data.end.row - data.start.row + 1
  const dc = data.end.col - data.start.col + 1
  const locs = Array.from({ length: n }, (_, i) => (lr > 1 ? { row: location.start.row + i, col: location.start.col } : { row: location.start.row, col: location.start.col + i }))
  if (n === 1) {
    if (dr > 1 && dc > 1) throw new Error('Data reference is not valid because the dimensions of the data and location ranges are not compatible.')
    return [{ location: locs[0], source: refText(dataSheet, data) }]
  }
  // Prefer splitting along the axis that matches the location's orientation.
  const byRows = lr > 1 ? dr === n : !(dc === n) && dr === n
  if (byRows) return locs.map((location, i) => ({ location, source: refText(dataSheet, { start: { row: data.start.row + i, col: data.start.col }, end: { row: data.start.row + i, col: data.end.col } }) }))
  if (dc === n) return locs.map((location, i) => ({ location, source: refText(dataSheet, { start: { row: data.start.row, col: data.start.col + i }, end: { row: data.end.row, col: data.start.col + i } }) }))
  throw new Error('Data reference is not valid because the dimensions of the data and location ranges are not compatible.')
}

/** Insert › Sparklines. `dataRef` is "A2:L5" or "Sheet2!A2:L5". Replaces sparklines already in the location cells. */
export function addSparklines(wb: Workbook, sheetId: string, type: SparklineType, dataRef: string, location: RangeAddress, opts?: CmdOpts): string {
  const sheet = wb.getSheet(sheetId)
  if (!sheet) throw new Error('Unknown sheet')
  const parsed = parseSheetRange(dataRef.trim().replace(/^=/, ''))
  if (!parsed) throw new Error('The reference for the data range is not valid.')
  const dataSheet = parsed.sheet ? wb.getSheetByName(parsed.sheet) : sheet
  if (!dataSheet) throw new Error(`Sheet "${parsed.sheet}" does not exist.`)
  const sparklines = splitSparklineSources(dataSheet.name, parsed.range, location)
  const id = newId('spark')
  wb.transact(opts?.label ?? 'Insert sparklines', () => {
    const taken = new Set(sparklines.map((s) => cellKey(s.location.row, s.location.col)))
    const kept = removeLocations(sheetSparklines(sheet), taken)
    wb.setSheetProp(sheetId, 'sparklines', [...kept, { id, type, sparklines, ...SPARKLINE_DEFAULTS[type] }])
  }, origin(opts))
  return id
}

function removeLocations(groups: SparklineGroup[], keys: Set<number>): SparklineGroup[] {
  return groups
    .map((g) => ({ ...g, sparklines: g.sparklines.filter((s) => !keys.has(cellKey(s.location.row, s.location.col))) }))
    .filter((g) => g.sparklines.length)
}

/** Sparkline › Clear: the sparklines inside `range`, or (wholeGroups) every group touching it. */
export function clearSparklines(wb: Workbook, sheetId: string, range: RangeAddress, wholeGroups = false, opts?: CmdOpts): void {
  const sheet = wb.getSheet(sheetId)
  if (!sheet) return
  const inRange = (l: { row: number; col: number }) => l.row >= range.start.row && l.row <= range.end.row && l.col >= range.start.col && l.col <= range.end.col
  const groups = sheetSparklines(sheet)
  const next = wholeGroups
    ? groups.filter((g) => !g.sparklines.some((s) => inRange(s.location)))
    : groups.map((g) => ({ ...g, sparklines: g.sparklines.filter((s) => !inRange(s.location)) })).filter((g) => g.sparklines.length)
  if (JSON.stringify(next) === JSON.stringify(groups)) return
  wb.transact(opts?.label ?? 'Clear sparklines', () => wb.setSheetProp(sheetId, 'sparklines', next), origin(opts))
}

/** Change type / colours / point markers of groups (Sparkline tab). */
export function updateSparklineGroups(wb: Workbook, sheetId: string, groupIds: string[], patch: Partial<Omit<SparklineGroup, 'id' | 'sparklines'>>, opts?: CmdOpts): void {
  const sheet = wb.getSheet(sheetId)
  if (!sheet) return
  const ids = new Set(groupIds)
  wb.transact(opts?.label ?? 'Sparkline format', () => {
    wb.setSheetProp(sheetId, 'sparklines', sheetSparklines(sheet).map((g) => (ids.has(g.id) ? { ...g, ...patch } : g)))
  }, origin(opts))
}

/** Groups with a sparkline inside any of `ranges`. */
export function groupsInRanges(sheet: Sheet, ranges: RangeAddress[]): SparklineGroup[] {
  return sheetSparklines(sheet).filter((g) =>
    g.sparklines.some((s) => ranges.some((r) => s.location.row >= r.start.row && s.location.row <= r.end.row && s.location.col >= r.start.col && s.location.col <= r.end.col))
  )
}

/** Locations after rows/columns are inserted or deleted (sparklines in deleted lines go away). */
export function shiftSparklineLocations(groups: SparklineGroup[], axis: 'row' | 'col', at: number, count: number, insert: boolean): SparklineGroup[] {
  return groups
    .map((g) => ({
      ...g,
      sparklines: g.sparklines.flatMap((s) => {
        const i = s.location[axis]
        if (i < at) return [s]
        if (insert) return [{ ...s, location: { ...s.location, [axis]: i + count } }]
        if (i < at + count) return []
        return [{ ...s, location: { ...s.location, [axis]: i - count } }]
      })
    }))
    .filter((g) => g.sparklines.length)
}

/** Rewrite sparkline source references for a structural change (via the engine's formula adjuster). */
export function adjustSparklineSources(groups: SparklineGroup[], adjust: (formula: string) => string): SparklineGroup[] {
  return groups.map((g) => ({ ...g, sparklines: g.sparklines.map((s) => ({ ...s, source: adjust(s.source) })) }))
}


/**
 * Cut/paste (moveRange): sparklines located in `from` move to the destination block (on another
 * sheet they join a copy of their group there); sparklines already in the destination are replaced,
 * like any other pasted-over content. Source references are adjusted separately by
 * adjustAllFormulas. Runs inside the caller's transaction.
 */
export function moveSparklineLocations(wb: Workbook, fromSheetId: string, from: RangeAddress, toSheetId: string, dRow: number, dCol: number): void {
  const src = wb.getSheet(fromSheetId)
  const dst = wb.getSheet(toSheetId)
  if (!src || !dst) return
  const inFrom = (l: { row: number; col: number }) => l.row >= from.start.row && l.row <= from.end.row && l.col >= from.start.col && l.col <= from.end.col
  const dest: RangeAddress = { start: { row: from.start.row + dRow, col: from.start.col + dCol }, end: { row: from.end.row + dRow, col: from.end.col + dCol } }
  const inDest = (l: { row: number; col: number }) => l.row >= dest.start.row && l.row <= dest.end.row && l.col >= dest.start.col && l.col <= dest.end.col
  const srcGroups = sheetSparklines(src)
  if (!srcGroups.some((g) => g.sparklines.some((s) => inFrom(s.location))) && !sheetSparklines(dst).some((g) => g.sparklines.some((s) => inDest(s.location)))) return
  const shift = (l: { row: number; col: number }) => ({ row: l.row + dRow, col: l.col + dCol })
  if (fromSheetId === toSheetId) {
    const next = srcGroups
      .map((g) => ({ ...g, sparklines: g.sparklines.flatMap((s) => (inFrom(s.location) ? [{ ...s, location: shift(s.location) }] : inDest(s.location) ? [] : [s])) }))
      .filter((g) => g.sparklines.length)
    wb.setSheetProp(fromSheetId, 'sparklines', next)
    return
  }
  const moved: SparklineGroup[] = []
  const left = srcGroups
    .map((g) => {
      const go = g.sparklines.filter((s) => inFrom(s.location))
      if (go.length) moved.push({ ...g, id: newId('spark'), sparklines: go.map((s) => ({ ...s, location: shift(s.location) })) })
      return { ...g, sparklines: g.sparklines.filter((s) => !inFrom(s.location)) }
    })
    .filter((g) => g.sparklines.length)
  wb.setSheetProp(fromSheetId, 'sparklines', left)
  const kept = sheetSparklines(dst)
    .map((g) => ({ ...g, sparklines: g.sparklines.filter((s) => !inDest(s.location)) }))
    .filter((g) => g.sparklines.length)
  wb.setSheetProp(toSheetId, 'sparklines', [...kept, ...moved])
}
