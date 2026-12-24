/**
 * Formulas as the user writes them: with the decimal sign and the list separator of the region (=SUM(1,5;A2)). The
 * workbook, the engine and files hold the invariant form (=SUM(1.5,A2)). Both have the same length, sign by sign, so
 * that a position in one is the position in the other. Function names are the same everywhere.
 */
import { region, type Region } from './region'

/** Stands for a sign that means nothing in the region, so that the formula is refused instead of read differently. */
export const STRAY = '`'

const plain = (r: Region): boolean => r.list === ',' && r.decimal === '.'
const IDENT = /[A-Za-z_\\\u0080-\uffff][\w.\\?\u0080-\uffff]*/y
const ARRAY_IDENT = /[A-Za-z_\u0080-\uffff][\w.?\u0080-\uffff]*/y
const digit = (c: string | undefined): boolean => c !== undefined && c >= '0' && c <= '9'

function convert(text: string, r: Region, toLocal: boolean): string {
  const from = toLocal ? '.' : r.decimal
  const to = toLocal ? r.decimal : '.'
  let out = ''
  let braces = 0
  let i = 0
  const copy = (end: number) => { out += text.slice(i, end); i = end }
  const before = () => out.trimEnd().slice(-1)
  while (i < text.length) {
    const ch = text[i]
    if (ch === '"' || ch === "'") {
      let j = i + 1
      while (j < text.length && (text[j] !== ch || text[j + 1] === ch)) j += text[j] === ch ? 2 : 1
      copy(Math.min(text.length, j + 1))
      continue
    }
    if (ch === '[') {
      // Table1[[#All],[Sales, net]]: only the sign between two parts is a separator; ' stands before a sign of a name.
      let depth = 0
      do {
        const c = text[i]
        if (c === "'" && depth) { copy(Math.min(text.length, i + 2)); continue }
        if (c === '[') depth++
        else if (c === ']') depth--
        out += c === (toLocal ? ',' : r.list) && before() === ']' && text.slice(i + 1).trimStart()[0] === '[' ? (toLocal ? r.list : ',') : c
        i++
      } while (i < text.length && depth > 0)
      continue
    }
    const ident = braces ? ARRAY_IDENT : IDENT
    ident.lastIndex = i
    const m = ident.exec(text)
    if (m) { copy(i + m[0].length); continue }
    if (digit(ch) || (ch === from && digit(text[i + 1]) && !/[\w.:)\]}\u0080-\uffff]/.test(before()))) {
      while (digit(text[i])) out += text[i++]
      // "1.:.5" is a range between trimmed rows, no number.
      if (text[i] === from && text[i + 1] !== ':') { out += to; i++; while (digit(text[i])) out += text[i++] }
      const e = /^[eE][+-]?\d+/.exec(text.slice(i, i + 8))
      if (e) copy(i + e[0].length)
      continue
    }
    i++
    if (ch === '{') braces++
    else if (ch === '}') braces = Math.max(0, braces - 1)
    if (toLocal) out += ch === ',' ? (braces ? r.arrayColumn : r.list) : ch
    else if (braces) out += ch === '\\' || ch === r.arrayColumn || (ch === '.' && r.decimal === ',') ? ',' : ch === ',' && r.decimal === ',' ? STRAY : ch
    else out += ch === r.list ? ',' : ch === r.decimal || (ch === '.' && text[i] !== ':' && before() !== ':') ? STRAY : ch
  }
  return out
}

/** The text of a formula, with or without "=", as the user sees it. */
export function localFormula(text: string, r: Region = region()): string {
  return plain(r) ? text : convert(text, r, true)
}

/** The text of a formula the user wrote, in the form it is kept in. */
export function invariantFormula(text: string, r: Region = region()): string {
  return plain(r) ? text : convert(text, r, false)
}

/** What was typed into a cell or a box that takes values and formulas: only a formula is changed. */
export const invariantInput = (text: string, r: Region = region()): string => (text.startsWith('=') ? invariantFormula(text, r) : text)
export const localInput = (text: string, r: Region = region()): string => (text.startsWith('=') ? localFormula(text, r) : text)

// ---------------------------------------------------------------------------
// Format codes in TEXT()
// ---------------------------------------------------------------------------

/** Letters that stand for day, month, year and hour in codes written with Excel in other languages. */
const LETTERS: Record<string, Record<string, string>> = {
  de: { t: 'd', j: 'y' }, fr: { j: 'd', a: 'y' }, es: { a: 'y' }, pt: { a: 'y' }, it: { g: 'd', a: 'y' }, nl: { j: 'y' }, da: { å: 'y' }, nb: { å: 'y' }, nn: { å: 'y' }, no: { å: 'y' }, sv: { å: 'y' },
  fi: { p: 'd', k: 'm', v: 'y', t: 'h' }, pl: { r: 'y' }, cs: { r: 'y' }, hu: { é: 'y', h: 'm', n: 'd', ó: 'h', p: 'm' }, tr: { g: 'd', a: 'm', y: 'y' }, ru: { д: 'd', м: 'm', г: 'y', ч: 'h', с: 's' }
}

/**
 * The code of TEXT(value, code) in the invariant form. In a region whose decimal sign is a comma, "#.##0,00" is read as
 * Excel does there, and the letters of its language are understood ("TT.MM.JJJJ"). Codes that are only sensible in the
 * invariant form ("#,##0.00", "0.0", "yyyy-mm-dd") keep it, so that a workbook from elsewhere gives the same.
 */
export function invariantCode(code: string, r: Region): string {
  if (plain(r)) return code
  const parts = code.split(/("[^"]*"?|\\[^]|\[[^\]]*\])/)
  const bare = parts.filter((_, i) => !(i % 2)).join('\u0000')
  let map: ((s: string) => string) | undefined
  if (r.decimal === ',' && /[0#?]/.test(bare)) {
    const invariant = /[0#?],[0#?]{3}(?![0#?,])[0#?]*\./.test(bare) || /#,##0(?![0#?])/.test(bare) || (/[0#?]\.(?:[0#?]{1,2}|[0#?]{4,})(?![0#?])/.test(bare) && !/\.[0#?]+,/.test(bare))
    if (!invariant) map = (s) => s.replace(/[.,]/g, (c, at: number) => (/[0#?.,]/.test(s[at - 1] ?? '') || /[0#?]/.test(s[at + 1] ?? '') ? (c === ',' ? '.' : ',') : c))
  } else {
    const letters = LETTERS[r.tag.split('-')[0]]
    if (letters && !/AM\/PM|general/i.test(bare)) {
      const keys = Object.keys(letters)
      const own = new RegExp(`[${keys.join('')}]`, 'i')
      // "dd/mm/yyyy" stays what it says, also where one of its letters means something else.
      const english = /y/i.test(bare) && !keys.some((k) => !/[dmyhs]/.test(k) && bare.toLowerCase().includes(k))
      if (own.test(bare) && !english && !/[^\p{L}\s.,:/\-\u0000]/u.test(bare)) map = (s) => s.replace(new RegExp(own.source, 'gi'), (c) => letters[c.toLowerCase()])
    }
  }
  return map ? parts.map((p, i) => (i % 2 ? p : map(p))).join('') : code
}

/** A format code as the region writes it: "#.##0,00" for "#,##0.00". The letters of dates stay as they are. */
export function localCode(code: string, r: Region = region()): string {
  if (plain(r) || r.decimal !== ',') return code
  return code.split(/("[^"]*"?|\\[^]|\[[^\]]*\])/).map((p, i) => (i % 2 ? p : p.replace(/[.,]/g, (c, at: number) => (/[0#?.,]/.test(p[at - 1] ?? '') || /[0#?]/.test(p[at + 1] ?? '') ? (c === ',' ? '.' : ',') : c)))).join('')
}
/** What was typed into a box for a format code; the code shown there before stays when it was not changed. */
export const typedCode = (typed: string, before?: string, r: Region = region()): string => (before !== undefined && typed === localCode(before, r) ? before : invariantCode(typed, r))

/** The parts of a list of references: "A1:A3,C1" or, where ";" separates lists, also "A1:A3;C1". Signs inside '…' do not count. */
export const referenceParts = (text: string, r: Region = region()): string[] =>
  (text.match(r.list === ';' ? /(?:'(?:[^']|'')*'|[^,;'])+/g : /(?:'(?:[^']|'')*'|[^,'])+/g) ?? []).map((t) => t.trim()).filter(Boolean)
/** Such a list as it is shown. */
export const shownReferences = (text: string, r: Region = region()): string =>
  r.list === ',' ? text : text.replace(/'(?:[^']|'')*'|, ?/g, (x) => (x[0] === "'" ? x : r.list))

/** Why a formula typed with the signs of another region is refused, or undefined when it is not for that. */
export function foreignSigns(typed: string, r: Region = region()): string | undefined {
  if (plain(r) || typed.includes(STRAY) || !invariantFormula(typed, r).includes(STRAY)) return undefined
  return `Your region writes the decimal sign as “${r.decimal}” and separates arguments with “${r.list}”, as in =ROUND(1${r.decimal}25${r.list}1). You can change this under File > Options > Regional format.`
}
