/** Keep every structured reference in the workbook right when tables and their columns change. */
import { MAX_COLS } from '../model/address'
import { tableAt } from '../model/tables'
import type { CellData, TableDef } from '../model/types'
import type { Sheet } from '../model/sheet'
import type { Workbook } from '../model/workbook'
import { formatStructured, mapStructured, structuredToA1 } from '../engine/structured'
import type { StructSpec } from '../engine/parser'

interface At {
  sheet: Sheet
  row: number | null
  col: number | null
}

/**
 * Rewrite formula text everywhere: cells, names, conditional formats, validation, charts, sparklines
 * and the formulas stored in tables. `maybe` is a cheap test that skips formulas that cannot change.
 * Runs inside the caller's transaction.
 */
export function rewriteFormulas(wb: Workbook, maybe: (formula: string) => boolean, fn: (formula: string, at: At) => string): void {
  // References follow on protected sheets too.
  wb.unguarded(() => rewriteAll(wb, maybe, fn))
}

function rewriteAll(wb: Workbook, maybe: (formula: string) => boolean, fn: (formula: string, at: At) => string): void {
  const run = (f: string, at: At): string => {
    if (!maybe(f)) return f
    const lead = /^\s*=/.exec(f)?.[0] ?? ''
    const next = fn(f.slice(lead.length), at)
    return lead + next
  }
  for (const sheet of wb.sheets) {
    const edits: [number, CellData][] = []
    sheet.cells.forEach((cell, key) => {
      if (cell.formula === undefined || !maybe(cell.formula)) return
      const next = fn(cell.formula, { sheet, row: Math.floor(key / MAX_COLS), col: key % MAX_COLS })
      if (next === cell.formula) return
      edits.push([key, { value: null, formula: next, ...(cell.styleId ? { styleId: cell.styleId } : {}), ...(cell.arrayRange ? { arrayRange: cell.arrayRange } : {}) }])
    })
    for (const [key, data] of edits) wb.setCell(sheet.id, Math.floor(key / MAX_COLS), key % MAX_COLS, data)
    const p = sheet.props
    const at: At = { sheet, row: null, col: null }
    const set = <K extends 'conditionalFormats' | 'dataValidations' | 'charts' | 'sparklines'>(key: K, next: (typeof p)[K]) => {
      if (JSON.stringify(next) !== JSON.stringify(p[key])) wb.setSheetProp(sheet.id, key, next)
    }
    set('conditionalFormats', p.conditionalFormats.map((cf) => {
      const here = { ...at, row: cf.ranges[0]?.start.row ?? null, col: cf.ranges[0]?.start.col ?? null }
      return { ...cf, rules: cf.rules.map((r) => (r.type === 'expression' ? { ...r, formula: run(r.formula, here) } : r.type === 'cellIs' ? { ...r, values: r.values.map((v) => run(v, here)) } : r)) }
    }))
    set('dataValidations', p.dataValidations.map((dv) => {
      const here = { ...at, row: dv.ranges[0]?.start.row ?? null, col: dv.ranges[0]?.start.col ?? null }
      return { ...dv, formulas: dv.formulas.map((f) => (dv.type === 'list' && !f.trimStart().startsWith('=') ? f : run(f, here))) }
    }))
    set('charts', p.charts.map((ch) => ({
      ...ch,
      series: ch.series.map((s) => ({
        ...s,
        values: run(s.values, at),
        ...(s.categories ? { categories: run(s.categories, at) } : {}),
        ...(s.xValues ? { xValues: run(s.xValues, at) } : {}),
        ...(s.sizes ? { sizes: run(s.sizes, at) } : {})
      }))
    })))
    if (p.sparklines) set('sparklines', p.sparklines.map((g) => ({ ...g, sparklines: g.sparklines.map((s) => ({ ...s, source: run(s.source, at) })) })))
    if (p.tables.some((t) => t.columns.some((c) => c.calculatedFormula !== undefined || c.totalsFormula !== undefined))) {
      const next = p.tables.map((t) => ({
        ...t,
        columns: t.columns.map((c, i) => {
          const col = t.range.start.col + i
          return {
            ...c,
            ...(c.calculatedFormula !== undefined ? { calculatedFormula: run(c.calculatedFormula, { sheet, row: t.range.start.row + (t.headerRow ? 1 : 0), col }) } : {}),
            ...(c.totalsFormula !== undefined ? { totalsFormula: run(c.totalsFormula, { sheet, row: t.range.end.row, col }) } : {})
          }
        })
      }))
      if (JSON.stringify(next) !== JSON.stringify(p.tables)) wb.setSheetProp(sheet.id, 'tables', next)
    }
  }
  const first = wb.sheets[0]
  if (first) {
    const names = wb.names.map((n) => ({ ...n, formula: run(n.formula, { sheet: (n.scopeSheetId && wb.getSheet(n.scopeSheetId)) || first, row: null, col: null }) }))
    if (names.some((n, i) => n.formula !== wb.names[i].formula)) wb.setNames(names)
  }
}

/** Does this reference (written at `at`) mean table `t`? */
const refersTo = (spec: StructSpec, t: Pick<TableDef, 'id' | 'name'>, at: At): boolean =>
  spec.table !== undefined ? spec.table.toUpperCase() === t.name.toUpperCase() : at.row !== null && at.col !== null && tableAt(at.sheet, at.row, at.col)?.id === t.id

const structured = (f: string) => f.includes('[')

/**
 * Columns of `t` were renamed (`names`: old column index -> new name) or removed (null). `t` holds the
 * OLD column list. A column range loses its removed ends; a reference with nothing left is #REF!.
 */
export function renameColumnRefs(wb: Workbook, t: TableDef, names: Map<number, string | null>): void {
  if (!names.size) return
  const index = new Map(t.columns.map((c, i) => [c.name.toLowerCase(), i]))
  const nameOf = (i: number) => (names.has(i) ? names.get(i)! : t.columns[i].name)
  rewriteFormulas(wb, structured, (f, at) => mapStructured(f, (spec) => {
    if (spec.col1 === undefined || !refersTo(spec, t, at)) return null
    const a = index.get(spec.col1.toLowerCase())
    const b = spec.col2 === undefined ? a : index.get(spec.col2.toLowerCase())
    if (a === undefined || b === undefined) return null
    let lo = Math.min(a, b)
    let hi = Math.max(a, b)
    while (lo <= hi && names.get(lo) === null) lo++
    while (hi >= lo && names.get(hi) === null) hi--
    if (lo > hi) return '#REF!'
    if (lo === Math.min(a, b) && hi === Math.max(a, b) && !names.has(lo) && !names.has(hi)) return null
    return formatStructured({ ...spec, col1: nameOf(lo), col2: lo === hi ? undefined : nameOf(hi) })
  }))
}

/** Table `t` is now called `name`. */
export function renameTableRefs(wb: Workbook, t: TableDef, name: string): void {
  const up = t.name.toUpperCase()
  rewriteFormulas(wb, (f) => f.toUpperCase().includes(up), (f) => mapStructured(f, (spec, bare) => {
    if (spec.table?.toUpperCase() !== up) return null
    return bare ? name : formatStructured({ ...spec, table: name })
  }, (n) => n.toUpperCase() === up))
}

/** Replace every reference to `t` (still in the model, on sheet `home`) by the cells it means. */
export function tableRefsToA1(wb: Workbook, home: Sheet, t: TableDef): void {
  const up = t.name.toUpperCase()
  rewriteFormulas(wb, (f) => structured(f) || f.toUpperCase().includes(up), (f, at) => mapStructured(f, (spec) => {
    if (!refersTo(spec, t, at)) return null
    // Rules, charts and names always name the sheet; a cell on the same sheet does not need to.
    const local = at.sheet === home && at.row !== null
    return structuredToA1(t, spec, at.row, local ? undefined : home.name)
  }, (n) => n.toUpperCase() === up))
}

/** Formulas on `sheet` that name tables by the names in `map` (upper case) use the new names. */
export function retargetTables(wb: Workbook, sheet: Sheet, map: Map<string, string>): void {
  if (!map.size) return
  rewriteFormulas(wb, (f) => {
    const up = f.toUpperCase()
    for (const k of map.keys()) if (up.includes(k)) return true
    return false
  }, (f, at) => (at.sheet !== sheet || at.row === null) ? f : mapStructured(f, (spec, bare) => {
    const to = spec.table && map.get(spec.table.toUpperCase())
    return !to ? null : bare ? to : formatStructured({ ...spec, table: to })
  }, (n) => map.has(n.toUpperCase())))
}

