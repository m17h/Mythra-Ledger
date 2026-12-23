/**
 * Conditional formats and data validations as things that lie on cells: cut out of an area, carried
 * by a copy and laid down again. The formulas of a rule are written for its first range's top-left
 * cell, so they are rewritten whenever that cell changes.
 */
import { rangesIntersect, type CellAddress, type RangeAddress } from '../model/address'
import { newId, type Workbook } from '../model/workbook'
import type { ConditionalFormat, ConditionalFormatRule, DataValidation } from '../model/types'

type Translate = (formula: string) => string

/** What is left of `r` without `cut` (up to four rectangles). */
export function subtractRange(r: RangeAddress, cut: RangeAddress): RangeAddress[] {
  if (!rangesIntersect(r, cut)) return [r]
  const out: RangeAddress[] = []
  const top = Math.max(r.start.row, cut.start.row), bottom = Math.min(r.end.row, cut.end.row)
  if (r.start.row < top) out.push({ start: { ...r.start }, end: { row: top - 1, col: r.end.col } })
  if (r.start.col < cut.start.col) out.push({ start: { row: top, col: r.start.col }, end: { row: bottom, col: cut.start.col - 1 } })
  if (r.end.col > cut.end.col) out.push({ start: { row: top, col: cut.end.col + 1 }, end: { row: bottom, col: r.end.col } })
  if (r.end.row > bottom) out.push({ start: { row: bottom + 1, col: r.start.col }, end: { ...r.end } })
  return out
}

const mapFormatRule = (rule: ConditionalFormatRule, f: Translate): ConditionalFormatRule =>
  rule.type === 'cellIs' ? { ...rule, values: rule.values.map(f) }
    : rule.type === 'expression' ? { ...rule, formula: f(rule.formula) }
      : rule

const mapFormat = (cf: ConditionalFormat, f: Translate): ConditionalFormat => ({ ...cf, rules: cf.rules.map((r) => mapFormatRule(r, f)) })

/** A literal list ("Yes,No") is not a formula. */
const mapValidation = (dv: DataValidation, f: Translate): DataValidation => ({
  ...dv,
  formulas: dv.formulas.map((t) => (dv.type === 'list' && !t.startsWith('=') ? t : t.startsWith('=') ? '=' + f(t.slice(1)) : f(t)))
})

function translator(wb: Workbook, from: CellAddress, to: CellAddress): Translate {
  const engine = wb.engine
  if (!engine || (from.row === to.row && from.col === to.col)) return (t) => t
  return (t) => {
    if (!t.trim()) return t
    try {
      return engine.translateFormula(t, from, to)
    } catch {
      return t
    }
  }
}

function carve<T extends { ranges: RangeAddress[] }>(wb: Workbook, list: T[], area: RangeAddress, map: (rule: T, f: Translate) => T): T[] {
  if (!list.some((x) => x.ranges.some((r) => rangesIntersect(r, area)))) return list
  return list.flatMap((x) => {
    const ranges = x.ranges.flatMap((r) => subtractRange(r, area))
    if (!ranges.length) return []
    return [{ ...map(x, translator(wb, x.ranges[0].start, ranges[0].start)), ranges }]
  })
}

/** The rules without the cells of `area`. */
export const carveFormats = (wb: Workbook, list: ConditionalFormat[], area: RangeAddress): ConditionalFormat[] => carve(wb, list, area, mapFormat)
export const carveValidations = (wb: Workbook, list: DataValidation[], area: RangeAddress): DataValidation[] => carve(wb, list, area, mapValidation)

/** A rule as the clipboard carries it. */
export interface ClipRule<T> {
  /** Formulas are written for `at`; `ranges` is empty. */
  rule: T
  at: CellAddress
  /** Offsets from the first copied cell. */
  ranges: RangeAddress[]
}

/** The lines of a copy: every line of `from`..`to`, or the given ones. */
const lineList = (from: number, to: number, given?: number[]): number[] => given ?? Array.from({ length: to - from + 1 }, (_, i) => from + i)

/** Runs of clipboard positions whose sheet line lies in from..to. */
function runs(lines: number[], from: number, to: number): [number, number][] {
  const out: [number, number][] = []
  lines.forEach((l, i) => {
    if (l < from || l > to) return
    const last = out[out.length - 1]
    if (last && last[1] === i - 1) last[1] = i
    else out.push([i, i])
  })
  return out
}

function capture<T extends { ranges: RangeAddress[] }>(wb: Workbook, list: T[], source: RangeAddress, rows: number[] | undefined, cols: number[] | undefined, map: (rule: T, f: Translate) => T): ClipRule<T>[] {
  const hit = list.filter((x) => x.ranges.some((r) => rangesIntersect(r, source)))
  if (!hit.length) return []
  const rl = lineList(source.start.row, source.end.row, rows)
  const cl = lineList(source.start.col, source.end.col, cols)
  return hit.flatMap((x) => {
    const ranges = x.ranges.flatMap((r) => {
      const cr = runs(cl, r.start.col, r.end.col)
      return runs(rl, r.start.row, r.end.row).flatMap(([r1, r2]) => cr.map(([c1, c2]) => ({ start: { row: r1, col: c1 }, end: { row: r2, col: c2 } })))
    })
    if (!ranges.length) return []
    const at = { row: rl[ranges[0].start.row], col: cl[ranges[0].start.col] }
    return [{ rule: structuredClone({ ...map(x, translator(wb, x.ranges[0].start, at)), ranges: [] }), at, ranges }]
  })
}

export const captureFormats = (wb: Workbook, list: ConditionalFormat[], source: RangeAddress, rows?: number[], cols?: number[]): ClipRule<ConditionalFormat>[] =>
  capture(wb, [...list].sort((a, b) => a.priority - b.priority), source, rows, cols, mapFormat)
export const captureValidations = (wb: Workbook, list: DataValidation[], source: RangeAddress, rows?: number[], cols?: number[]): ClipRule<DataValidation>[] =>
  capture(wb, list, source, rows, cols, mapValidation)

/** Where a copy lands: its size (after transposing) and how often it repeats. */
export interface PasteTiles {
  start: CellAddress
  h: number
  w: number
  tilesR: number
  tilesC: number
  transpose: boolean
  /** The covered area, clipped to the sheet. */
  area: RangeAddress
}

/** A rule's ranges at the destination; repeats that touch are one range. */
function placed(ranges: RangeAddress[], t: PasteTiles): RangeAddress[] {
  const out: RangeAddress[] = []
  for (const r0 of ranges) {
    const r = t.transpose ? { start: { row: r0.start.col, col: r0.start.row }, end: { row: r0.end.col, col: r0.end.row } } : r0
    const fullR = r.start.row === 0 && r.end.row === t.h - 1
    const fullC = r.start.col === 0 && r.end.col === t.w - 1
    for (let i = 0; i < (fullR ? 1 : t.tilesR); i++) {
      for (let j = 0; j < (fullC ? 1 : t.tilesC); j++) {
        const top = t.start.row + i * t.h, left = t.start.col + j * t.w
        const x = {
          start: { row: top + r.start.row, col: left + r.start.col },
          end: { row: fullR ? t.area.end.row : Math.min(t.area.end.row, top + r.end.row), col: fullC ? t.area.end.col : Math.min(t.area.end.col, left + r.end.col) }
        }
        if (x.start.row <= x.end.row && x.start.col <= x.end.col) out.push(x)
      }
    }
  }
  return out
}

/** Lay copied conditional formats down, above the others as in Excel. `merge` keeps the ones already there. */
export function pasteFormats(wb: Workbook, sheetId: string, clip: ClipRule<ConditionalFormat>[] | undefined, tiles: PasteTiles, merge = false): void {
  const list = wb.getSheet(sheetId)!.props.conditionalFormats
  const kept = merge ? list : carveFormats(wb, list, tiles.area)
  const added = (clip ?? []).flatMap((c) => {
    const ranges = placed(c.ranges, tiles)
    return ranges.length ? [{ ...structuredClone(mapFormat(c.rule, translator(wb, c.at, ranges[0].start))), id: newId('cf'), ranges }] : []
  })
  if (!added.length && kept === list) return
  const next = [...added, ...[...kept].sort((a, b) => a.priority - b.priority)]
  wb.setSheetProp(sheetId, 'conditionalFormats', added.length ? next.map((cf, i) => ({ ...cf, priority: i + 1 })) : kept)
}

/** Lay copied validations down; cells copied without one lose theirs. */
export function pasteValidations(wb: Workbook, sheetId: string, clip: ClipRule<DataValidation>[] | undefined, tiles: PasteTiles): void {
  const list = wb.getSheet(sheetId)!.props.dataValidations
  const kept = carveValidations(wb, list, tiles.area)
  const added = (clip ?? []).flatMap((c) => {
    const ranges = placed(c.ranges, tiles)
    return ranges.length ? [{ ...structuredClone(mapValidation(c.rule, translator(wb, c.at, ranges[0].start))), id: newId('dv'), ranges }] : []
  })
  if (added.length || kept !== list) wb.setSheetProp(sheetId, 'dataValidations', [...kept, ...added])
}
