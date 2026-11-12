/**
 * Formula tokenizer (input has NO leading "=").
 *
 * Produces a lossless token stream: concatenating every token's `text` gives
 * back the input exactly. Used by the parser, by reference adjustment
 * (insert/delete rows, copy/fill) and by the UI to colour references in the
 * formula bar.
 */
import { MAX_COLS, MAX_ROWS, type RangeAddress } from '../model/address'

export type TokenType =
  | 'number'
  | 'string'
  | 'bool'
  | 'error'
  | 'ref'
  | 'name'
  | 'function'
  | 'structured'
  | 'operator'
  | 'open'
  | 'close'
  | 'comma'
  | 'semicolon'
  | 'arrayOpen'
  | 'arrayClose'
  | 'whitespace'
  | 'unknown'

/** Parsed reference details for `ref` tokens. Coordinates are 0-based and normalized (r1<=r2, c1<=c2). */
export interface RefInfo {
  /** Sheet name as written (unquoted), when sheet-qualified. */
  sheet?: string
  /** End sheet of a 3D reference (Sheet1:Sheet3!A1). */
  sheet2?: string
  /** `error` = `Sheet1!#REF!` style broken reference. */
  kind: 'cell' | 'range' | 'cols' | 'rows' | 'error'
  r1: number
  c1: number
  r2: number
  c2: number
  /** Absolute ($) flags for start/end row/col. */
  ar1: boolean
  ac1: boolean
  ar2: boolean
  ac2: boolean
  /** Trim-range operator on a range: `A1.:A9` leading, `A1:.A9` trailing, `A1.:.A9` all (blank edge rows/cols are dropped). */
  trim?: 'leading' | 'trailing' | 'all'
}

export interface Token {
  type: TokenType
  /** Exact source text. */
  text: string
  /** Offset into the formula (0-based, excluding any leading "="). */
  start: number
  /** Exclusive end offset. */
  end: number
  /** Decoded literal (number, string contents, boolean), operator text, or function/name text. */
  value?: string | number | boolean
  /** For `ref` tokens. */
  ref?: RefInfo
  /** For `ref` tokens: the referenced range (UI convenience). */
  range?: RangeAddress
  /** For `ref`/`name` tokens: sheet name when qualified. */
  sheet?: string
  /** Tokenizer-level problem (e.g. unterminated string). */
  error?: string
}

const ERROR_LITERALS = ['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A', '#SPILL!', '#CALC!', '#GETTING_DATA', '#CONNECT!', '#BLOCKED!', '#BUSY!']

const WORD_CHAR = /[A-Za-z0-9_.\\? -￿]/
const NAME_START = /[A-Za-z_\\ -￿]/

function colFromLetters(s: string): number {
  let n = 0
  for (let i = 0; i < s.length; i++) n = n * 26 + ((s.charCodeAt(i) & ~32) - 64)
  return n - 1
}

const CELL_RE = /^(\$?)([A-Za-z]{1,3})(\$?)([0-9]{1,7})/
const COLS_RE = /^(\$?)([A-Za-z]{1,3})(\.?):(\.?)(\$?)([A-Za-z]{1,3})/
const ROWS_RE = /^(\$?)([0-9]{1,7})(\.?):(\.?)(\$?)([0-9]{1,7})/

function trimKind(lead: boolean, trail: boolean): RefInfo['trim'] {
  return lead && trail ? 'all' : lead ? 'leading' : trail ? 'trailing' : undefined
}

interface CellMatch {
  len: number
  row: number
  col: number
  absRow: boolean
  absCol: boolean
}

function matchCell(s: string, i: number): CellMatch | null {
  const m = CELL_RE.exec(s.slice(i, i + 13))
  if (!m) return null
  const col = colFromLetters(m[2])
  const row = parseInt(m[4], 10) - 1
  if (col < 0 || col >= MAX_COLS || row < 0 || row >= MAX_ROWS) return null
  const end = i + m[0].length
  const next = s[end]
  // A1B, LOG10(, A1.x, A1[ ... are not cell references
  if (next !== undefined && (WORD_CHAR.test(next) || next === '(' || next === '[' || next === '!')) return null
  return { len: m[0].length, row, col, absRow: m[3] === '$', absCol: m[1] === '$' }
}

function makeRange(info: RefInfo): RangeAddress {
  return { start: { row: info.r1, col: info.c1 }, end: { row: info.r2, col: info.c2 } }
}

/** Try to read a reference (cell, range, cols, rows) at position i. */
function matchReference(s: string, i: number): { len: number; info: Omit<RefInfo, 'sheet' | 'sheet2'> } | null {
  // #REF! after a sheet prefix
  if (s.startsWith('#REF!', i) || s.startsWith('#ref!', i)) {
    return { len: 5, info: { kind: 'error', r1: 0, c1: 0, r2: 0, c2: 0, ar1: false, ac1: false, ar2: false, ac2: false } }
  }
  const a = matchCellLoose(s, i)
  if (a) {
    // range A1:B2 ? (optionally with trim dots: A1.:B2, A1:.B2, A1.:.B2)
    let p = i + a.len
    const lead = s[p] === '.' && s[p + 1] === ':'
    if (lead) p++
    if (s[p] === ':') {
      const trail = s[p + 1] === '.'
      const q = p + 1 + (trail ? 1 : 0)
      const b = matchCell(s, q)
      if (b) {
        const swapR = b.row < a.row
        const swapC = b.col < a.col
        const trim = trimKind(lead, trail)
        return {
          len: q + b.len - i,
          info: {
            ...(trim ? { trim } : {}),
            kind: 'range',
            r1: swapR ? b.row : a.row,
            r2: swapR ? a.row : b.row,
            c1: swapC ? b.col : a.col,
            c2: swapC ? a.col : b.col,
            ar1: swapR ? b.absRow : a.absRow,
            ar2: swapR ? a.absRow : b.absRow,
            ac1: swapC ? b.absCol : a.absCol,
            ac2: swapC ? a.absCol : b.absCol
          }
        }
      }
    }
    const cm = matchCell(s, i)
    if (cm) {
      return {
        len: cm.len,
        info: { kind: 'cell', r1: cm.row, r2: cm.row, c1: cm.col, c2: cm.col, ar1: cm.absRow, ar2: cm.absRow, ac1: cm.absCol, ac2: cm.absCol }
      }
    }
  }
  const cm = COLS_RE.exec(s.slice(i, i + 11))
  if (cm) {
    const end = i + cm[0].length
    const next = s[end]
    if (!(next !== undefined && (WORD_CHAR.test(next) || next === '(' || next === '!'))) {
      const x = colFromLetters(cm[2])
      const y = colFromLetters(cm[6])
      if (x >= 0 && y >= 0 && x < MAX_COLS && y < MAX_COLS) {
        const sw = y < x
        const trim = trimKind(cm[3] === '.', cm[4] === '.')
        return {
          len: cm[0].length,
          info: {
            ...(trim ? { trim } : {}),
            kind: 'cols',
            r1: 0,
            r2: MAX_ROWS - 1,
            c1: sw ? y : x,
            c2: sw ? x : y,
            ar1: false,
            ar2: false,
            ac1: sw ? cm[5] === '$' : cm[1] === '$',
            ac2: sw ? cm[1] === '$' : cm[5] === '$'
          }
        }
      }
    }
  }
  const rm = ROWS_RE.exec(s.slice(i, i + 19))
  if (rm) {
    const end = i + rm[0].length
    const next = s[end]
    if (!(next !== undefined && (WORD_CHAR.test(next) || next === '(' || next === '!' || next === ':'))) {
      const x = parseInt(rm[2], 10) - 1
      const y = parseInt(rm[6], 10) - 1
      if (x >= 0 && y >= 0 && x < MAX_ROWS && y < MAX_ROWS) {
        const sw = y < x
        const trim = trimKind(rm[3] === '.', rm[4] === '.')
        return {
          len: rm[0].length,
          info: {
            ...(trim ? { trim } : {}),
            kind: 'rows',
            c1: 0,
            c2: MAX_COLS - 1,
            r1: sw ? y : x,
            r2: sw ? x : y,
            ac1: false,
            ac2: false,
            ar1: sw ? rm[5] === '$' : rm[1] === '$',
            ar2: sw ? rm[1] === '$' : rm[5] === '$'
          }
        }
      }
    }
  }
  return null
}

/** Like matchCell, but allows a following ':' (start of a range). */
function matchCellLoose(s: string, i: number): CellMatch | null {
  const m = CELL_RE.exec(s.slice(i, i + 13))
  if (!m) return null
  const col = colFromLetters(m[2])
  const row = parseInt(m[4], 10) - 1
  if (col < 0 || col >= MAX_COLS || row < 0 || row >= MAX_ROWS) return null
  return { len: m[0].length, row, col, absRow: m[3] === '$', absCol: m[1] === '$' }
}

/** Read an unquoted word usable as a sheet name: letters, digits, _ . and non-ASCII. */
function readWord(s: string, i: number): number {
  let j = i
  while (j < s.length && /[A-Za-z0-9_. -￿]/.test(s[j])) j++
  return j
}

function isSheetPrefixAt(s: string, i: number): boolean {
  const w = readWord(s, i)
  if (w === i) return false
  if (s[w] === '!') return true
  if (s[w] === ':') {
    const w2 = readWord(s, w + 1)
    return w2 > w + 1 && s[w2] === '!'
  }
  return false
}

/** Find the matching ']' for a structured reference starting at '[' position i. Returns index after it, or -1. */
function scanBrackets(s: string, i: number): number {
  let depth = 0
  for (let j = i; j < s.length; j++) {
    const ch = s[j]
    if (ch === "'") {
      j++ // escaped char
      continue
    }
    if (ch === '[') depth++
    else if (ch === ']') {
      depth--
      if (depth === 0) return j + 1
    }
  }
  return -1
}

/** Tokenize a formula (without leading "="). Never throws. */
export function tokenize(formula: string): Token[] {
  const s = formula
  const n = s.length
  const out: Token[] = []
  let i = 0

  const push = (type: TokenType, start: number, end: number, extra?: Partial<Token>) => {
    out.push({ type, text: s.slice(start, end), start, end, ...extra })
  }

  while (i < n) {
    const ch = s[i]
    const start = i

    // whitespace
    if (ch === ' ' || ch === '\n' || ch === '\r' || ch === '\t') {
      while (i < n && (s[i] === ' ' || s[i] === '\n' || s[i] === '\r' || s[i] === '\t')) i++
      push('whitespace', start, i)
      continue
    }

    // string literal
    if (ch === '"') {
      let j = i + 1
      let val = ''
      let closed = false
      while (j < n) {
        if (s[j] === '"') {
          if (s[j + 1] === '"') {
            val += '"'
            j += 2
            continue
          }
          closed = true
          j++
          break
        }
        val += s[j++]
      }
      push('string', start, j, closed ? { value: val } : { value: val, error: 'Unterminated string' })
      i = j
      continue
    }

    // '#': spill operator or error literal
    if (ch === '#') {
      const prev = out[out.length - 1]
      if (prev && (prev.type === 'ref' || prev.type === 'close' || prev.type === 'name')) {
        // A1# — but not when it's actually an error literal following e.g. "A1 " (whitespace prevents this branch)
        const upperRest = s.slice(i, i + 14).toUpperCase()
        if (!ERROR_LITERALS.some((e) => upperRest.startsWith(e))) {
          push('operator', start, i + 1, { value: '#' })
          i++
          continue
        }
      }
      const upper = s.slice(i, i + 14).toUpperCase()
      const lit = ERROR_LITERALS.find((e) => upper.startsWith(e))
      if (lit) {
        push('error', start, i + lit.length, { value: lit })
        i += lit.length
        continue
      }
      push('unknown', start, i + 1, { error: 'Unexpected #' })
      i++
      continue
    }

    // numbers / row ranges (unless this is a digit-leading sheet name like 2024!A1)
    const digitSheet = ch >= '0' && ch <= '9' && isSheetPrefixAt(s, i)
    if (!digitSheet && ((ch >= '0' && ch <= '9') || (ch === '.' && s[i + 1] >= '0' && s[i + 1] <= '9'))) {
      const rr = /^[0-9]/.test(ch) ? matchReference(s, i) : null
      if (rr && rr.info.kind === 'rows') {
        const info = rr.info as RefInfo
        push('ref', start, i + rr.len, { ref: info, range: makeRange(info) })
        i += rr.len
        continue
      }
      const m = /^(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?/.exec(s.slice(i))!
      push('number', start, i + m[0].length, { value: parseFloat(m[0]) })
      i += m[0].length
      continue
    }

    // structured reference without table: [@Col], [[#This Row],[Col]]
    if (ch === '[') {
      const end = scanBrackets(s, i)
      if (end < 0) {
        push('unknown', start, n, { error: 'Unterminated structured reference' })
        i = n
        continue
      }
      push('structured', start, end)
      i = end
      continue
    }

    // identifiers, references, sheet prefixes
    if (ch === '$' || ch === "'" || NAME_START.test(ch) || (ch >= '0' && ch <= '9')) {
      let sheet: string | undefined
      let sheet2: string | undefined
      let j = i
      if (ch === "'") {
        // quoted sheet name
        let k = i + 1
        let name = ''
        let closed = false
        while (k < n) {
          if (s[k] === "'") {
            if (s[k + 1] === "'") {
              name += "'"
              k += 2
              continue
            }
            closed = true
            k++
            break
          }
          name += s[k++]
        }
        if (!closed || s[k] !== '!') {
          push('unknown', start, k, { error: closed ? "Expected '!' after sheet name" : 'Unterminated sheet name' })
          i = k
          continue
        }
        const colon = name.indexOf(':')
        if (colon > 0) {
          sheet = name.slice(0, colon)
          sheet2 = name.slice(colon + 1)
        } else sheet = name
        j = k + 1
      } else if (ch !== '$') {
        const w = readWord(s, i)
        if (w > i && s[w] === '!') {
          sheet = s.slice(i, w)
          j = w + 1
        } else if (w > i && s[w] === ':') {
          const w2 = readWord(s, w + 1)
          if (w2 > w + 1 && s[w2] === '!') {
            sheet = s.slice(i, w)
            sheet2 = s.slice(w + 1, w2)
            j = w2 + 1
          }
        }
      }

      const ref = matchReference(s, j)
      if (ref) {
        const info: RefInfo = { ...ref.info }
        if (sheet !== undefined) info.sheet = sheet
        if (sheet2 !== undefined) info.sheet2 = sheet2
        push('ref', start, j + ref.len, { ref: info, range: makeRange(info), sheet })
        i = j + ref.len
        continue
      }

      // name / function / boolean / structured (possibly sheet-qualified name)
      if (j < n && NAME_START.test(s[j])) {
        let k = j + 1
        while (k < n && WORD_CHAR.test(s[k])) k++
        const word = s.slice(j, k)
        if (sheet === undefined && s[k] === '(') {
          push('function', start, k, { value: word })
          i = k
          continue
        }
        if (sheet === undefined && s[k] === '[') {
          const end = scanBrackets(s, k)
          if (end < 0) {
            push('unknown', start, n, { error: 'Unterminated structured reference' })
            i = n
            continue
          }
          push('structured', start, end, { value: word })
          i = end
          continue
        }
        const upper = word.toUpperCase()
        if (sheet === undefined && (upper === 'TRUE' || upper === 'FALSE')) {
          push('bool', start, k, { value: upper === 'TRUE' })
          i = k
          continue
        }
        push('name', start, k, { value: word, sheet })
        i = k
        continue
      }
      // a sheet prefix followed by garbage, or a stray '$'
      const end = Math.max(j, i + 1)
      push('unknown', start, end, { error: sheet !== undefined ? 'Invalid reference after sheet name' : 'Unexpected character' })
      i = end
      continue
    }

    // operators & punctuation
    const two = s.slice(i, i + 2)
    if (two === '<>' || two === '<=' || two === '>=') {
      push('operator', start, i + 2, { value: two })
      i += 2
      continue
    }
    switch (ch) {
      case '+':
      case '-':
      case '*':
      case '/':
      case '^':
      case '&':
      case '=':
      case '<':
      case '>':
      case '%':
      case ':':
      case '@':
        push('operator', start, i + 1, { value: ch })
        break
      case '(':
        push('open', start, i + 1)
        break
      case ')':
        push('close', start, i + 1)
        break
      case ',':
        push('comma', start, i + 1)
        break
      case ';':
        push('semicolon', start, i + 1)
        break
      case '{':
        push('arrayOpen', start, i + 1)
        break
      case '}':
        push('arrayClose', start, i + 1)
        break
      default:
        push('unknown', start, i + 1, { error: `Unexpected character '${ch}'` })
    }
    i++
  }
  return out
}

/** Format a reference back to A1 text (with sheet prefix when present). */
export function formatRefInfo(info: RefInfo, quote: (name: string) => string): string {
  let prefix = ''
  if (info.sheet !== undefined) {
    prefix = info.sheet2 !== undefined ? quote3D(info.sheet, info.sheet2, quote) : quote(info.sheet)
    prefix += '!'
  }
  const col = (c: number, abs: boolean) => (abs ? '$' : '') + colLetters(c)
  const row = (r: number, abs: boolean) => (abs ? '$' : '') + (r + 1)
  const colon = info.trim === 'all' ? '.:.' : info.trim === 'leading' ? '.:' : info.trim === 'trailing' ? ':.' : ':'
  switch (info.kind) {
    case 'error':
      return prefix + '#REF!'
    case 'cell':
      return prefix + col(info.c1, info.ac1) + row(info.r1, info.ar1)
    case 'range':
      return prefix + col(info.c1, info.ac1) + row(info.r1, info.ar1) + colon + col(info.c2, info.ac2) + row(info.r2, info.ar2)
    case 'cols':
      return prefix + col(info.c1, info.ac1) + colon + col(info.c2, info.ac2)
    case 'rows':
      return prefix + row(info.r1, info.ar1) + colon + row(info.r2, info.ar2)
  }
}

function quote3D(a: string, b: string, quote: (name: string) => string): string {
  const qa = quote(a)
  const qb = quote(b)
  if (qa.startsWith("'") || qb.startsWith("'")) return `'${a.replace(/'/g, "''")}:${b.replace(/'/g, "''")}'`
  return `${qa}:${qb}`
}

export function colLetters(col: number): string {
  let s = ''
  let n = col + 1
  while (n > 0) {
    const rem = (n - 1) % 26
    s = String.fromCharCode(65 + rem) + s
    n = Math.floor((n - 1) / 26)
  }
  return s
}
