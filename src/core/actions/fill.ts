/** The arguments of a step as it runs: references moved, {Inputs} filled in. */
import { formatAddress, formatRange, parseSheetRange, quoteSheetName, type CellAddress, type RangeAddress } from '../model/address'
import { mapRefs, PLACEHOLDERS, shiftArg, type RefKind } from './refs'
import type { ActionStep, InputType, InputValue } from './types'

/** Something {Name} stands for. `sheet`: a sheet name; `id`: an object made by an earlier step. */
export interface Filled { type: InputType | 'sheet' | 'id'; value: InputValue }
export type Fillings = ReadonlyMap<string, Filled>

export interface FillContext {
  fillings: Fillings
  /** How far relative references move. */
  dRow: number
  dCol: number
}

const key = (placeholder: string) => placeholder.slice(1, -1).toLowerCase()
const has = (text: string, f: Fillings) => [...text.matchAll(PLACEHOLDERS)].some((m) => f.has(key(m[0])))

export function fillStep(step: ActionStep, c: FillContext): Record<string, unknown> {
  const move = !step.fixed && (c.dRow !== 0 || c.dCol !== 0)
  const args = mapRefs(step.tool, step.args, (v, kind, axis) => {
    const moved = move ? shiftArg(v, kind, axis, c.dRow, c.dCol) : v
    return typeof moved === 'string' && has(moved, c.fillings) ? (mark(fillRef(moved, kind, c.fillings)) as string) : moved
  })
  return fillRest(args, c.fillings) as Record<string, unknown>
}

/** Values already filled in as references or formulas are not looked at again: their text is not ours. */
class Done {
  constructor(readonly value: unknown) {}
  toString(): string { return String(this.value) }
}
const mark = (value: unknown) => new Done(value) as unknown

function fillRest(v: unknown, f: Fillings): unknown {
  if (v instanceof Done) return v.value
  if (typeof v === 'string') return fillText(v, f)
  if (Array.isArray(v)) return v.map((x) => fillRest(x, f))
  if (v && typeof v === 'object') return Object.fromEntries(Object.entries(v).map(([k, x]) => [k, fillRest(x, f)]))
  return v
}

const plain = (x: Filled): string => String(x.value)

/** Names, titles, texts: the value itself when nothing else is there (a number stays a number). */
function fillText(text: string, f: Fillings): unknown {
  if (!text.includes('{')) return text
  const whole = f.get(key(text))
  if (whole && text.startsWith('{') && text.endsWith('}')) return whole.value
  return text.replace(PLACEHOLDERS, (m) => { const x = f.get(key(m)); return x ? plain(x) : m })
}

function fillRef(text: string, kind: RefKind, f: Fillings): unknown {
  if (kind === 'formula' || ((kind === 'typed' || kind === 'either') && text.startsWith('='))) return fillFormula(text, f)
  if (kind === 'either') return String(fillText(text, f))
  const whole = f.get(key(text))
  if (kind === 'typed') {
    if (!whole || !text.startsWith('{') || !text.endsWith('}')) {
      const words = [...text.matchAll(PLACEHOLDERS)].some((m) => { const x = f.get(key(m[0])); return x && x.type !== 'number' && x.type !== 'date' })
      return words ? { value: String(fillText(text, f)) } : String(fillText(text, f))
    }
    // A date is typed, so that the cell shows it as one; text never becomes a formula or a number.
    return whole.type === 'date' || whole.type === 'number' ? whole.value : { value: whole.value }
  }
  return text.replace(PLACEHOLDERS, (m) => { const x = f.get(key(m)); return x ? (x.type === 'sheet' ? quoteSheetName(plain(x)) : plain(x)) : m })
}

const HERE = new RegExp(PLACEHOLDERS.source, 'uy')
/** In a formula every value is written as a literal of its type, so that it cannot change what the formula does. */
export function fillFormula(text: string, f: Fillings): string {
  let out = '', quote = ''
  for (let i = 0; i < text.length; i++) {
    const ch = text[i]
    if (ch === '{') {
      HERE.lastIndex = i
      const m = HERE.exec(text), x = m ? f.get(key(m[0])) : undefined
      if (m && x) {
        out += quote === '"' ? plain(x).replaceAll('"', '""') : quote === "'" ? plain(x).replaceAll("'", "''") : literal(x)
        i += m[0].length - 1
        continue
      }
    }
    // A doubled quote inside a text closes and opens it again, which comes to the same.
    if (quote) { if (ch === quote) quote = '' } else if (ch === '"' || ch === "'") quote = ch
    out += ch
  }
  return out
}

function literal(x: Filled): string {
  switch (x.type) {
    case 'range': return plain(x)
    case 'sheet': return quoteSheetName(plain(x))
    case 'number': { const n = Number(x.value); return n < 0 ? `(${n})` : String(n) }
    case 'date': { const d = parseIsoDate(plain(x)); if (d) return `DATE(${d.year},${d.month},${d.day})` }
  }
  return `"${plain(x).replaceAll('"', '""')}"`
}

/** "2026-12-31", or null when there is no such day. */
export function parseIsoDate(text: string): { year: number; month: number; day: number } | null {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(text)
  if (!m) return null
  const [year, month, day] = m.slice(1).map(Number), d = new Date(Date.UTC(year, month - 1, day))
  return year >= 1900 && d.getUTCMonth() === month - 1 && d.getUTCDate() === day ? { year, month, day } : null
}

/** What {selection} and {cell} stand for. */
export function selectionFillings(range: RangeAddress, active: CellAddress): [string, Filled][] {
  return [['selection', { type: 'range', value: formatRange(range) }], ['cell', { type: 'range', value: formatAddress(active) }]]
}

/** Checks a value for an input. Throws with the name of the input. */
export function checkInput(name: string, type: InputType, value: InputValue | undefined, choices?: readonly string[]): Filled {
  const text = String(value ?? '').trim(), bad = (why: string) => new Error(`${name}: ${why}`)
  switch (type) {
    case 'number': {
      const n = typeof value === 'number' ? value : text === '' ? NaN : Number(text)
      if (!Number.isFinite(n)) throw bad('enter a number.')
      return { type, value: n }
    }
    case 'range': {
      const p = parseSheetRange(text)
      if (!p) throw bad('enter cells such as A1:B10.')
      return { type, value: (p.sheet === undefined ? '' : quoteSheetName(p.sheet) + '!') + text.slice(text.lastIndexOf('!') + 1).toUpperCase() }
    }
    case 'date': if (!parseIsoDate(text)) throw bad('enter a date such as 2026-12-31.'); return { type, value: text }
    case 'choice': if (!choices?.includes(String(value))) throw bad('choose one of the entries.'); return { type, value: String(value) }
    case 'text': if (String(value ?? '').length > 32767) throw bad('this text is too long.'); return { type, value: String(value ?? '') }
  }
}
