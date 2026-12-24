/** Data > Consolidate: one table out of several, by position or by the labels of rows and columns. */
import { formatAddress, formatRange, quoteSheetName, rangeSize, rangesIntersect, type CellAddress, type RangeAddress } from '../model/address'
import { isError, type CellValue } from '../model/types'
import { outlineLevels } from '../model/outline'
import type { Sheet } from '../model/sheet'
import type { Workbook } from '../model/workbook'
import { varP, varS } from '../analysis/stats'
import { average, product, sum } from '../engine/functions/stats'
import { assertWholeArrays } from './arrays'
import type { CmdOpts } from './index'
import { outlineGroups, setGroupCollapsed, setOutlineLevels } from './outline'
import { bookPlaces, parsePlaces, type Place } from './places'
import { typedFormula } from './links'
import { showLinks, type WorkbookLink } from '../links'
import { Report } from './report'
import { SUBTOTAL_FUNCTIONS } from './subtotal'

export interface ConsolidateOptions {
  /** One of SUBTOTAL_FUNCTIONS' ids. */
  fn: string
  /** References, also to other sheets. */
  refs: string[]
  topLabels?: boolean
  leftLabels?: boolean
  /** Formulas that point at the sources, in outline groups, instead of values. */
  link?: boolean
  /** Other workbooks the references name ('C:\\data\\[Book.xlsx]Sheet1'!A1:B9), with the values read from them. */
  books?: WorkbookLink[]
  /** Fail rather than write over cells that hold something. */
  onlyEmpty?: boolean
}

/** Worksheet functions for the linked results. */
const FORMULA: Record<string, string> = { sum: 'SUM', count: 'COUNTA', average: 'AVERAGE', max: 'MAX', min: 'MIN', product: 'PRODUCT', countNums: 'COUNT', stdDev: 'STDEV', stdDevp: 'STDEVP', var: 'VAR', varp: 'VARP' }

function total(fn: string, all: CellValue[]): CellValue {
  const bad = all.find(isError)
  if (fn === 'count') return all.filter((v) => v !== null).length || null
  if (bad) return bad
  const n = all.filter((v): v is number => typeof v === 'number')
  if (!n.length) return null
  const div: CellValue = { type: 'error', code: '#DIV/0!' }
  switch (fn) {
    case 'sum': return sum(n)
    case 'countNums': return n.length
    case 'average': return average(n)
    case 'max': return n.reduce((a, b) => Math.max(a, b))
    case 'min': return n.reduce((a, b) => Math.min(a, b))
    case 'product': return product(n)
    case 'stdDevp': return Math.sqrt(varP(n))
    case 'varp': return varP(n)
    default: return n.length < 2 ? div : fn === 'stdDev' ? Math.sqrt(varS(n)) : varS(n)
  }
}

interface Source {
  sheet: Sheet
  /** Sheet part of a reference to it, with its exclamation mark. */
  prefix: string
  label: string
  data: RangeAddress
  /** Label (or position) of every data row and column. */
  rows: string[]
  cols: string[]
}

const MAX_CELLS = 2_000_000

/** Puts the result at `at` and returns the range it fills. */
export function consolidate(wb: Workbook, sheetId: string, at: CellAddress, o: ConsolidateOptions, opts?: CmdOpts): RangeAddress {
  const sheet = wb.getSheet(sheetId)
  if (!sheet) throw new Error('That sheet no longer exists.')
  if (!FORMULA[o.fn] || !SUBTOTAL_FUNCTIONS.some((f) => f.id === o.fn)) throw new Error('Choose a function.')
  const places: (Place & { sheet?: Sheet; prefix?: string })[] = []
  for (const text of o.refs) {
    const p = parsePlaces(wb, sheetId, text) ?? bookPlaces(wb, text, o.books ?? [])
    if (!p) throw new Error(`"${text}" is not a valid reference.`)
    places.push(...p)
  }
  if (!places.length) throw new Error('Add at least one reference to consolidate.')

  // Labels in order of first appearance; upper and lower case are the same.
  const labels = { rows: new Map<string, CellValue>(), cols: new Map<string, CellValue>() }
  const formats = new Map<string, string>()
  const left = !!o.leftLabels, top = !!o.topLabels
  let cells = 0
  const sources = places.map((p): Source => {
    const s = p.sheet ?? wb.getSheet(p.sheetId)!, used = s.cells.bounds()
    const r = { start: { ...p.range.start }, end: { row: Math.min(p.range.end.row, Math.max(p.range.start.row, used?.end.row ?? 0)), col: Math.min(p.range.end.col, Math.max(p.range.start.col, used?.end.col ?? 0)) } }
    const data = { start: { row: r.start.row + (top ? 1 : 0), col: r.start.col + (left ? 1 : 0) }, end: r.end }
    if (data.start.row > data.end.row || data.start.col > data.end.col) throw new Error('A reference is too small: it needs data next to its labels.')
    const size = rangeSize(data)
    cells += size.rows * size.cols
    if (cells > MAX_CELLS) throw new Error('That is too much data to consolidate at once.')
    const take = (map: Map<string, CellValue>, v: CellValue | undefined, i: number) => {
      const key = v === undefined ? `#${i}` : v === null ? '' : typeof v === 'object' ? v.code : String(v).trim().toLowerCase()
      if (key !== '' && !map.has(key)) map.set(key, v ?? null)
      return key
    }
    return {
      sheet: s, data, prefix: p.prefix ? showLinks(o.books, p.prefix) : `${quoteSheetName(s.name)}!`, label: s.name.replace(/^\[\d+\]/, ''),
      rows: Array.from({ length: size.rows }, (_, i) => take(labels.rows, left ? s.getValue(data.start.row + i, r.start.col) : undefined, i)),
      cols: Array.from({ length: size.cols }, (_, i) => take(labels.cols, top ? s.getValue(r.start.row, data.start.col + i) : undefined, i))
    }
  })
  const rowKeys = [...labels.rows.keys()], colKeys = [...labels.cols.keys()]
  if (!rowKeys.length || !colKeys.length) throw new Error('No labels were found in the references.')

  const sheetOf = (p: Place) => p.sheetId === sheetId
  if (o.link && places.some(sheetOf)) throw new Error('Links to source data need the result on another sheet than the sources. Choose another sheet, or turn the links off.')

  // Every source cell belongs to a row label and a column label.
  const found = new Map<string, { src: Source; row: number; col: number }[]>()
  for (const src of sources) src.rows.forEach((rk, i) => {
    if (rk === '') return
    src.cols.forEach((ck, j) => {
      if (ck === '') return
      const key = `${rk}\n${ck}`, row = src.data.start.row + i, col = src.data.start.col + j
      const v = src.sheet.getValue(row, col)
      if (v === null && !o.link) return
      const f = wb.styles.get(src.sheet.styleIdAt(row, col)).numberFormat
      if (f && f !== 'General' && !formats.has(ck)) formats.set(ck, f)
      const l = found.get(key)
      if (l) l.push({ src, row, col })
      else found.set(key, [{ src, row, col }])
    })
  })

  // With links: under each label the rows it comes from, then the line that sums them up.
  const lead = (left ? 1 : 0) + (o.link && left ? 1 : 0)
  const details = o.link ? rowKeys.map((rk) => sources.flatMap((src) => src.rows.flatMap((k, i) => (k === rk ? [{ src, row: src.data.start.row + i }] : [])))) : []
  const height = (top ? 1 : 0) + rowKeys.length + details.reduce((n, d) => n + d.length, 0), width = lead + colKeys.length
  const out: RangeAddress = { start: { ...at }, end: { row: at.row + height - 1, col: at.col + width - 1 } }
  if (out.end.row >= 1_048_576 || out.end.col >= 16_384) throw new Error('The result does not fit on the sheet there.')
  if (places.some((p) => p.sheetId === sheetId && rangesIntersect(p.range, out))) throw new Error('The result would overlap a source. Choose another place for it.')
  if (o.onlyEmpty) for (let col = out.start.col; col <= out.end.col; col++) if (sheet.cells.someInColumn(col, (_, c) => c.value !== null || c.formula !== undefined, out.start.row, out.end.row)) throw new Error(`The result would replace data in ${formatRange(out)}. Ask the user, then use overwrite: true, or choose another place.`)
  assertWholeArrays(sheet, out)

  wb.transact(opts?.label ?? 'Consolidate', () => {
    const w = new Report(wb, sheetId, at)
    if (top) colKeys.forEach((k, j) => w.put(0, lead + j, labels.cols.get(k) ?? null))
    const levels = outlineLevels(sheet.props.rowGroups), groups: [number, number][] = []
    let row = top ? 1 : 0
    rowKeys.forEach((rk, i) => {
      const first = row
      for (const d of details[i] ?? []) {
        if (left) w.put(row, 1, d.src.label)
        colKeys.forEach((ck, j) => {
          const cols = d.src.cols.flatMap((k, c) => (k === ck ? [d.src.data.start.col + c] : []))
          const f = formats.get(ck)
          if (cols.length) w.put(row, lead + j, { formula: typedFormula(wb, cols.map((c) => `${d.src.prefix}${formatAddress({ row: d.row, col: c }, true, true)}`).join('+')) }, f ? { numberFormat: f } : undefined, false)
        })
        levels.set(at.row + row, (levels.get(at.row + row) ?? 0) + 1)
        row++
      }
      if (o.link) groups.push([at.row + first, at.row + row - 1])
      if (left) w.put(row, 0, labels.rows.get(rk) ?? null)
      colKeys.forEach((ck, j) => {
        const f = formats.get(ck), style = f ? { numberFormat: f } : undefined, hits = found.get(`${rk}\n${ck}`)
        if (!o.link) { w.put(row, lead + j, total(o.fn, (hits ?? []).map((h) => h.src.sheet.getValue(h.row, h.col))), style); return }
        if (!hits) return
        const col = at.col + lead + j, a = formatAddress({ row: at.row + first, col }), b = formatAddress({ row: at.row + row - 1, col })
        w.put(row, lead + j, { formula: `${FORMULA[o.fn]}(${a === b ? a : `${a}:${b}`})` }, style)
      })
      row++
    })
    if (o.link) {
      if (sheet.props.summaryAbove) wb.setSheetProp(sheetId, 'summaryAbove', undefined)
      setOutlineLevels(wb, sheet, 'row', levels)
      for (const [start, end] of groups) for (const g of outlineGroups(sheet, 'row')) if (g.start === start && g.end === end) setGroupCollapsed(wb, sheetId, 'row', g, true, opts)
    }
    w.fit()
  }, opts?.origin ?? 'user')
  return out
}
