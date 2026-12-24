/**
 * Lightweight formula tokenizer used by the editor for reference colouring,
 * point mode, autocomplete and F4. Pure TS (no DOM) — unit tested.
 * Not a full parser: the engine owns real parsing.
 */
import { parseRange, type RangeAddress } from '@core/model/address'
import { invariantFormula } from '@core/locale/formulaText'
import { region } from '@core/locale/region'

export type TokenType = 'op' | 'open' | 'close' | 'sep' | 'string' | 'number' | 'ref' | 'func' | 'name' | 'error' | 'bool' | 'ws' | 'other'

export interface Token {
  type: TokenType
  text: string
  start: number
  end: number
  /** For refs: optional sheet name and the parsed range. */
  sheet?: string
  range?: RangeAddress
}

// `.:` / `:.` / `.:.` are the trim-range operators (A1:.A10).
const REF_BODY = String.raw`(?:\$?[A-Za-z]{1,3}\$?\d{1,7}(?:\.?:\.?\$?[A-Za-z]{1,3}\$?\d{1,7})?|\$?[A-Za-z]{1,3}\.?:\.?\$?[A-Za-z]{1,3}|\$?\d{1,7}\.?:\.?\$?\d{1,7})`
const SHEET_PREFIX = String.raw`(?:'(?:[^']|'')+'|[A-Za-z_À-￿][\w.À-￿]*)!`
const REF_RE = new RegExp(String.raw`^(${SHEET_PREFIX})?(${REF_BODY})(?![\w(!])`)
const NUM_RE = /^(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?/
const IDENT_RE = /^[A-Za-z_\\À-￿][\w.À-￿]*/
const ERR_RE = /^#(?:NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|SPILL!|CALC!|GETTING_DATA|CONNECT!|BLOCKED!|BUSY!)/i

/** The tokens of a formula as it is typed, with the separators of the region. */
export function tokenize(typed: string): Token[] {
  const text = typed.startsWith('=') ? invariantFormula(typed) : typed
  const out = tokens(text)
  if (text !== typed) for (const t of out) t.text = typed.slice(t.start, t.end)
  return out
}

function tokens(text: string): Token[] {
  const out: Token[] = []
  let i = text.startsWith('=') ? 1 : 0
  if (i === 1) out.push({ type: 'op', text: '=', start: 0, end: 1 })
  while (i < text.length) {
    const rest = text.slice(i)
    const ch = text[i]
    let m: RegExpExecArray | null
    if (/\s/.test(ch)) {
      let j = i
      while (j < text.length && /\s/.test(text[j])) j++
      out.push({ type: 'ws', text: text.slice(i, j), start: i, end: j })
      i = j
      continue
    }
    if (ch === '"') {
      let j = i + 1
      while (j < text.length) {
        if (text[j] === '"') {
          if (text[j + 1] === '"') j += 2
          else { j++; break }
        } else j++
      }
      out.push({ type: 'string', text: text.slice(i, j), start: i, end: j })
      i = j
      continue
    }
    if ((m = ERR_RE.exec(rest))) {
      out.push({ type: 'error', text: m[0], start: i, end: i + m[0].length })
      i += m[0].length
      continue
    }
    if ((m = REF_RE.exec(rest))) {
      let sheet: string | undefined
      if (m[1]) {
        sheet = m[1].slice(0, -1)
        if (sheet.startsWith("'")) sheet = sheet.slice(1, -1).replace(/''/g, "'")
      }
      const range = parseRange(m[2].replace(/\.?:\.?/, ':')) ?? undefined
      if (range) {
        out.push({ type: 'ref', text: m[0], start: i, end: i + m[0].length, sheet, range })
        i += m[0].length
        continue
      }
    }
    if ((m = NUM_RE.exec(rest))) {
      out.push({ type: 'number', text: m[0], start: i, end: i + m[0].length })
      i += m[0].length
      continue
    }
    if ((m = IDENT_RE.exec(rest))) {
      const word = m[0]
      const after = text[i + word.length]
      const upper = word.toUpperCase()
      const type: TokenType = after === '(' ? 'func' : upper === 'TRUE' || upper === 'FALSE' ? 'bool' : 'name'
      out.push({ type, text: word, start: i, end: i + word.length })
      i += word.length
      continue
    }
    if (ch === '(' || ch === '{') out.push({ type: 'open', text: ch, start: i, end: i + 1 })
    else if (ch === ')' || ch === '}') out.push({ type: 'close', text: ch, start: i, end: i + 1 })
    else if (ch === ',' || ch === ';') out.push({ type: 'sep', text: ch, start: i, end: i + 1 })
    else if ('+-*/^&=<>%:@#'.includes(ch)) {
      const two = text.slice(i, i + 2)
      if (two === '<=' || two === '>=' || two === '<>') {
        out.push({ type: 'op', text: two, start: i, end: i + 2 })
        i += 2
        continue
      }
      out.push({ type: 'op', text: ch, start: i, end: i + 1 })
    } else out.push({ type: 'other', text: ch, start: i, end: i + 1 })
    i++
  }
  return out
}

export const isFormulaText = (text: string) => text.startsWith('=') || text.startsWith('+') && text.length > 1

/** Excel's reference highlight palette (in order of appearance). */
export const REF_COLORS = ['#3b78e7', '#e2483d', '#7e3fb8', '#2c9a4b', '#c1521a', '#127e8f', '#c2185b', '#8c6d1f']

export interface ColoredRef {
  token: Token
  color: string
}

/** Refs in a formula with colours; identical ref text shares a colour. */
export function coloredRefs(text: string): ColoredRef[] {
  if (!text.startsWith('=')) return []
  const byText = new Map<string, string>()
  const out: ColoredRef[] = []
  for (const t of tokenize(text)) {
    if (t.type !== 'ref') continue
    const key = t.text.replace(/\$/g, '').toUpperCase()
    let color = byText.get(key)
    if (!color) {
      color = REF_COLORS[byText.size % REF_COLORS.length]
      byText.set(key, color)
    }
    out.push({ token: t, color })
  }
  return out
}

/** True when a cell reference may be inserted at `caret` (point mode). */
export function canInsertRef(text: string, caret: number): boolean {
  if (!text.startsWith('=')) return false
  let i = caret - 1
  while (i >= 0 && text[i] === ' ') i--
  if (i < 0) return false
  // inside a string?
  let quotes = 0
  for (let j = 0; j < caret; j++) if (text[j] === '"') quotes++
  if (quotes % 2 === 1) return false
  // caret must be at end of text or before an operator/close/separator/space
  const nextCh = text[caret]
  if (nextCh !== undefined && !/[\s)+\-*/^&=<>,;:%}]/.test(nextCh)) return false
  // After the decimal sign of a region that writes 1,5 a number goes on.
  if (text[i] === region().decimal) return false
  return '=(,;+-*/^&<>:{'.includes(text[i])
}

/** Token (ref) that ends exactly at caret or contains it. */
export function refAt(text: string, caret: number): Token | null {
  for (const t of tokenize(text)) if (t.type === 'ref' && caret >= t.start && caret <= t.end) return t
  return null
}

/** Autocomplete context: identifier prefix immediately before caret that could be a function name. */
export function autocompletePrefix(text: string, caret: number): { prefix: string; start: number } | null {
  if (!text.startsWith('=')) return null
  let j = caret
  while (j > 1 && /[\w.]/.test(text[j - 1])) j--
  const prefix = text.slice(j, caret)
  if (!prefix || !/^[A-Za-z_]/.test(prefix)) return null
  if (text[caret] && /[\w.(]/.test(text[caret])) return null
  let k = j - 1
  while (k >= 0 && text[k] === ' ') k--
  if (k < 0 || !'=(,;+-*/^&<>:{'.includes(text[k])) return null
  let quotes = 0
  for (let q = 0; q < j; q++) if (text[q] === '"') quotes++
  if (quotes % 2) return null
  return { prefix, start: j }
}

/** Innermost unclosed function call around the caret, and which argument the caret is in. */
export function functionAtCaret(text: string, caret: number): { name: string; argIndex: number } | null {
  if (!text.startsWith('=')) return null
  const toks = tokenize(text.slice(0, caret))
  const stack: { name: string | null; arg: number }[] = []
  for (let i = 0; i < toks.length; i++) {
    const t = toks[i]
    if (t.type === 'open') {
      const prev = toks[i - 1]
      stack.push({ name: prev && prev.type === 'func' ? prev.text.toUpperCase() : null, arg: 0 })
    } else if (t.type === 'close') stack.pop()
    else if (t.type === 'sep' && stack.length) stack[stack.length - 1].arg++
  }
  for (let i = stack.length - 1; i >= 0; i--) if (stack[i].name) return { name: stack[i].name!, argIndex: stack[i].arg }
  return null
}

/** F4: cycle A1 -> $A$1 -> A$1 -> $A1 -> A1 for the reference at the caret. */
export function cycleAbsolute(text: string, caret: number): { text: string; caret: number } | null {
  const t = refAt(text, caret)
  if (!t) return null
  const bang = t.text.lastIndexOf('!')
  const prefix = bang >= 0 ? t.text.slice(0, bang + 1) : ''
  const body = t.text.slice(prefix.length)
  const parts = body.split(':')
  const cyc = (p: string) => {
    const m = /^(\$?)([A-Za-z]*)(\$?)(\d*)$/.exec(p)
    if (!m) return p
    const [, ac, col, ar, row] = m
    if (!col || !row) {
      // whole col/row refs toggle $ only
      return p.startsWith('$') ? p.replace(/\$/g, '') : '$' + p
    }
    const state = (ac ? 2 : 0) + (ar ? 1 : 0) // 0: A1, 3: $A$1, 1: A$1, 2: $A1
    const nextState = state === 0 ? 3 : state === 3 ? 1 : state === 1 ? 2 : 0
    return `${nextState & 2 ? '$' : ''}${col}${nextState & 1 ? '$' : ''}${row}`
  }
  const firstState = parts[0]
  void firstState
  const replaced = prefix + parts.map(cyc).join(':')
  const out = text.slice(0, t.start) + replaced + text.slice(t.end)
  return { text: out, caret: t.start + replaced.length }
}

/** Format a range reference as typed in point mode. */
export function refText(range: RangeAddress, sheetName?: string): string {
  const a1 = (r: number, c: number) => colLetters(c) + (r + 1)
  const body =
    range.start.row === range.end.row && range.start.col === range.end.col
      ? a1(range.start.row, range.start.col)
      : `${a1(range.start.row, range.start.col)}:${a1(range.end.row, range.end.col)}`
  if (!sheetName) return body
  const quoted = /^[A-Za-z_][A-Za-z0-9_.]*$/.test(sheetName) && !/^[A-Za-z]{1,3}\d+$/.test(sheetName) ? sheetName : `'${sheetName.replace(/'/g, "''")}'`
  return `${quoted}!${body}`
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
