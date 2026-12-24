/**
 * Conditional-formatting evaluation for rendering. Pure TS (no DOM).
 * Uses wb.engine.evaluate for formula rules; literal numbers/strings are
 * handled locally so common rules work even without a full engine.
 */
import { MAX_COLS, rangesIntersect, type CellAddress, type RangeAddress } from '../model/address'
import type { Sheet } from '../model/sheet'
import { mergeStyle } from '../model/styles'
import { resolveColor, resolveStyle } from '../model/theme'
import type { CellStyle, CellValue, ConditionalFormat, ConditionalFormatRule } from '../model/types'
import { errorText, isError } from '../model/types'
import type { Workbook } from '../model/workbook'

/** What the rules make of a cell, in real colours (theme colours are already resolved). */
export interface CfResult {
  style?: CellStyle
  /** Color-scale background. */
  fill?: string
  dataBar?: { fraction: number; color: string; gradient: boolean; negative?: boolean }
  icon?: { set: string; index: number; count: number }
  hideValue?: boolean
}

type Stats = { nums: number[]; sorted: number[]; min: number; max: number; mean: number; counts: Map<string, number> }

function keyOf(v: CellValue): string | null {
  if (v === null || v === '') return null
  if (typeof v === 'string') return 's:' + v.toLowerCase()
  if (typeof v === 'number') return 'n:' + v
  if (typeof v === 'boolean') return 'b:' + v
  return 'e:' + errorText(v)
}

function scalar(v: CellValue | CellValue[][]): CellValue {
  if (Array.isArray(v)) return (v[0]?.[0] ?? null) as CellValue
  return v
}

function truthy(v: CellValue): boolean {
  if (typeof v === 'boolean') return v
  if (typeof v === 'number') return v !== 0
  if (typeof v === 'string') return v.toUpperCase() === 'TRUE'
  return false
}

export function hexToRgb(hex: string): [number, number, number] {
  const h = hex.replace('#', '')
  const full = h.length === 3 ? h.split('').map((c) => c + c).join('') : h
  const n = parseInt(full.slice(0, 6), 16)
  return [(n >> 16) & 255, (n >> 8) & 255, n & 255]
}

export function mixColors(a: string, b: string, t: number): string {
  const [r1, g1, b1] = hexToRgb(a)
  const [r2, g2, b2] = hexToRgb(b)
  const m = (x: number, y: number) => Math.round(x + (y - x) * t).toString(16).padStart(2, '0')
  return `#${m(r1, r2)}${m(g1, g2)}${m(b1, b2)}`
}

export const ICON_SET_SIZES: Record<string, number> = {
  '3Arrows': 3, '3ArrowsGray': 3, '3TrafficLights1': 3, '3TrafficLights2': 3, '3Signs': 3, '3Symbols': 3, '3Symbols2': 3, '3Flags': 3, '3Stars': 3, '3Triangles': 3,
  '4Arrows': 4, '4ArrowsGray': 4, '4TrafficLights': 4, '4Rating': 4, '4RedToBlack': 4,
  '5Arrows': 5, '5ArrowsGray': 5, '5Rating': 5, '5Quarters': 5
}

export class CfEvaluator {
  private formats: ConditionalFormat[]
  private stats = new Map<string, Stats>()
  private evalCache = new Map<string, CellValue>()

  constructor(private wb: Workbook, private sheet: Sheet) {
    this.formats = [...sheet.props.conditionalFormats].sort((a, b) => a.priority - b.priority)
  }

  get empty(): boolean {
    return this.formats.length === 0
  }

  /** Formats intersecting a visible window (for a quick skip). */
  relevant(window: RangeAddress): boolean {
    return this.formats.some((f) => f.ranges.some((r) => rangesIntersect(r, window)))
  }

  private statsFor(cf: ConditionalFormat): Stats {
    let s = this.stats.get(cf.id)
    if (s) return s
    const nums: number[] = []
    const counts = new Map<string, number>()
    const used = this.sheet.usedRange()
    for (const r of cf.ranges) {
      if (!used) break
      const clip: RangeAddress = {
        start: { row: Math.max(r.start.row, used.start.row), col: Math.max(r.start.col, used.start.col) },
        end: { row: Math.min(r.end.row, used.end.row), col: Math.min(r.end.col, used.end.col) }
      }
      if (clip.start.row > clip.end.row || clip.start.col > clip.end.col) continue
      for (const [, cell] of this.sheet.cellsInRange(clip)) {
        const v = cell.value
        if (typeof v === 'number') nums.push(v)
        const k = keyOf(v)
        if (k) counts.set(k, (counts.get(k) ?? 0) + 1)
      }
    }
    const sorted = [...nums].sort((a, b) => a - b)
    const mean = nums.length ? nums.reduce((a, b) => a + b, 0) / nums.length : 0
    s = { nums, sorted, min: sorted[0] ?? 0, max: sorted[sorted.length - 1] ?? 0, mean, counts }
    this.stats.set(cf.id, s)
    return s
  }

  /** Evaluate a rule operand (formula text without "=") for a cell, shifting relative refs from the range's top-left. */
  private operand(text: string, cf: ConditionalFormat, at: CellAddress): CellValue {
    const t = text.trim().replace(/^=/, '')
    if (/^[-+]?(\d+\.?\d*|\.\d+)(e[-+]?\d+)?$/i.test(t)) return parseFloat(t)
    if (/^".*"$/.test(t)) return t.slice(1, -1).replace(/""/g, '"')
    if (/^(TRUE|FALSE)$/i.test(t)) return t.toUpperCase() === 'TRUE'
    const engine = this.wb.engine
    if (!engine) return null
    const tl = cf.ranges[0]?.start ?? at
    const key = `${t}@${at.row},${at.col}`
    if (this.evalCache.has(key)) return this.evalCache.get(key)!
    let v: CellValue = null
    try {
      const f = tl.row === at.row && tl.col === at.col ? t : engine.translateFormula(t, tl, at)
      v = scalar(engine.evaluate(f, this.sheet.id, at))
    } catch {
      v = null
    }
    this.evalCache.set(key, v)
    return v
  }

  private compare(a: CellValue, b: CellValue): number | null {
    if (typeof a === 'number' && typeof b === 'number') return a - b
    if (a === null && typeof b === 'number') return -b
    if (typeof a === 'string' && typeof b === 'string') return a.localeCompare(b, undefined, { sensitivity: 'base' })
    if (typeof a === 'string' && typeof b === 'number') return 1
    if (typeof a === 'number' && typeof b === 'string') return -1
    if (typeof a === 'boolean' && typeof b === 'boolean') return Number(a) - Number(b)
    return null
  }

  private matches(rule: ConditionalFormatRule, cf: ConditionalFormat, v: CellValue, at: CellAddress): boolean {
    switch (rule.type) {
      case 'cellIs': {
        if (isError(v)) return false
        const x = this.operand(rule.values[0] ?? '', cf, at)
        const c = this.compare(v, x)
        if (c === null && rule.operator !== 'notEqual') return false
        switch (rule.operator) {
          case 'greaterThan': return c! > 0
          case 'lessThan': return c! < 0
          case 'greaterThanOrEqual': return c! >= 0
          case 'lessThanOrEqual': return c! <= 0
          case 'equal': return c === 0
          case 'notEqual': return c !== 0
          case 'between':
          case 'notBetween': {
            const y = this.operand(rule.values[1] ?? '', cf, at)
            const lo = this.compare(v, x), hi = this.compare(v, y)
            if (lo === null || hi === null) return rule.operator === 'notBetween'
            const inside = (lo >= 0 && hi <= 0) || (lo <= 0 && hi >= 0)
            return rule.operator === 'between' ? inside : !inside
          }
        }
        return false
      }
      case 'expression':
        return truthy(this.operand(rule.formula, cf, at))
      case 'containsText': {
        if (typeof v !== 'string' && typeof v !== 'number') return rule.operator === 'notContains'
        const s = String(v).toLowerCase()
        const t = rule.text.toLowerCase()
        if (rule.operator === 'contains') return s.includes(t)
        if (rule.operator === 'notContains') return !s.includes(t)
        if (rule.operator === 'beginsWith') return s.startsWith(t)
        return s.endsWith(t)
      }
      case 'top10': {
        if (typeof v !== 'number') return false
        const st = this.statsFor(cf)
        if (!st.sorted.length) return false
        const n = rule.percent ? Math.max(1, Math.floor((st.sorted.length * rule.rank) / 100)) : rule.rank
        if (rule.bottom) return v <= st.sorted[Math.min(st.sorted.length, n) - 1]
        return v >= st.sorted[Math.max(0, st.sorted.length - n)]
      }
      case 'aboveAverage': {
        if (typeof v !== 'number') return false
        const st = this.statsFor(cf)
        return rule.below ? v < st.mean : v > st.mean
      }
      case 'duplicateValues': {
        const k = keyOf(v)
        if (!k) return false
        const n = this.statsFor(cf).counts.get(k) ?? 0
        return rule.unique ? n === 1 : n > 1
      }
      case 'blanks': {
        const blank = v === null || v === '' || (typeof v === 'string' && v.trim() === '')
        return rule.not ? !blank : blank
      }
      default:
        return false
    }
  }

  private stopValue(stop: string, st: Stats): number {
    const [kind, arg] = stop.split(':')
    const p = parseFloat(arg)
    switch (kind) {
      case 'min': return st.min
      case 'max': return st.max
      case 'num': return p
      case 'percent': return st.min + ((st.max - st.min) * p) / 100
      case 'percentile': {
        if (!st.sorted.length) return 0
        const idx = (p / 100) * (st.sorted.length - 1)
        const lo = Math.floor(idx)
        const hi = Math.ceil(idx)
        return st.sorted[lo] + (st.sorted[hi] - st.sorted[lo]) * (idx - lo)
      }
      default: return st.min
    }
  }

  /** Result for one cell, or null when no format applies. */
  evaluate(row: number, col: number): CfResult | null {
    if (!this.formats.length) return null
    let res: CfResult | null = null
    const stack: CellStyle[] = []
    const cell = this.sheet.cells.peek(row * MAX_COLS + col)
    const v = cell?.value ?? null
    const at = { row, col }
    for (const cf of this.formats) {
      if (!cf.ranges.some((r) => row >= r.start.row && row <= r.end.row && col >= r.start.col && col <= r.end.col)) continue
      let stop = false
      for (const rule of cf.rules) {
        if (rule.type === 'colorScale') {
          if (typeof v !== 'number' || res?.fill) continue
          const st = this.statsFor(cf)
          const stops = rule.stops.map((s) => this.stopValue(s, st))
          const colors = rule.colors.map((c) => resolveColor(c, this.wb.theme.colors))
          let fill = colors[0]
          if (v <= stops[0]) fill = colors[0]
          else if (v >= stops[stops.length - 1]) fill = colors[colors.length - 1]
          else
            for (let i = 0; i < stops.length - 1; i++) {
              if (v >= stops[i] && v <= stops[i + 1]) {
                const t = stops[i + 1] === stops[i] ? 0 : (v - stops[i]) / (stops[i + 1] - stops[i])
                fill = mixColors(colors[i], colors[i + 1], t)
                break
              }
            }
          res = { ...(res ?? {}), fill }
        } else if (rule.type === 'dataBar') {
          if (typeof v !== 'number' || res?.dataBar) continue
          const st = this.statsFor(cf)
          const lo = Math.min(0, st.min)
          const span = st.max - lo || 1
          const fraction = Math.max(0, Math.min(1, (v - lo) / span))
          res = { ...(res ?? {}), dataBar: { fraction: Math.max(0.02, fraction), color: this.wb.color(rule.color), gradient: rule.gradient !== false, negative: v < 0 } }
        } else if (rule.type === 'iconSet') {
          if (typeof v !== 'number' || res?.icon) continue
          const st = this.statsFor(cf)
          const count = ICON_SET_SIZES[rule.iconSet] ?? 3
          const span = st.max - st.min
          const frac = span ? (v - st.min) / span : 1
          let index = Math.min(count - 1, Math.floor(frac * count))
          if (rule.reverse) index = count - 1 - index
          res = { ...(res ?? {}), icon: { set: rule.iconSet, index, count }, hideValue: rule.showValue === false }
        } else if (this.matches(rule, cf, v, at)) {
          if ('style' in rule && rule.style) stack.push(rule.style)
          if (cf.stopIfTrue) stop = true
        }
      }
      if (stop) break
    }
    if (stack.length) {
      // higher priority (earlier) wins: apply lowest priority first
      let s: CellStyle = {}
      for (let i = stack.length - 1; i >= 0; i--) s = mergeStyle(s, stack[i])
      res = { ...(res ?? {}), style: resolveStyle(s, this.wb.theme) }
    }
    return res
  }
}

/** Keys for quick lookup of CF formats in a sheet (for UI listing). */
export function cfRangesText(cf: ConditionalFormat): string {
  const a1 = (a: CellAddress) => colLetters(a.col) + (a.row + 1)
  return cf.ranges.map((r) => (r.start.row === r.end.row && r.start.col === r.end.col ? a1(r.start) : `${a1(r.start)}:${a1(r.end)}`)).join(',')
}

function colLetters(col: number): string {
  let s = ''
  let n = col + 1
  while (n > 0) {
    const rem = (n - 1) % 26
    s = String.fromCharCode(65 + rem) + s
    n = Math.floor((n - 1) / 26)
  }
  return s
}

export const cellKeyOf = (row: number, col: number) => row * MAX_COLS + col
