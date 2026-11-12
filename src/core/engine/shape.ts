/**
 * Formula "shapes": a fast, allocation-light scan that splits a formula into its literal text and
 * its plain A1 references (cells and cell:cell ranges on the formula's own sheet).
 *
 * Two formulas with the same shape key tokenize identically except for those reference tokens, so
 * they parse to the same AST with only the `ref` nodes differing. The engine uses this to parse
 * each shape once (a sheet of 800k filled-down formulas has a handful of shapes) and to rewrite
 * references for structural changes without re-tokenizing.
 *
 * The scan mirrors the tokenizer's rules for the subset it accepts and returns null for anything
 * else (sheet-qualified or quoted references, whole rows/columns, trim ranges, structured
 * references, unusual characters), which callers handle with the full tokenizer/parser. The
 * engine additionally verifies the first formula of every shape against the real parser.
 */
import { MAX_COLS, MAX_ROWS } from '../model/address'
import { parseFormula, type Node } from './parser'
import type { RefInfo } from './tokenizer'

export interface Shape {
  /** Literal text with each reference replaced by a placeholder (\u0001 cell, \u0002 range). */
  key: string
  /** References in source order, normalized like the tokenizer (r1<=r2, c1<=c2). */
  refs: RefInfo[]
  /** [start, end) offsets of each reference in the formula. */
  spans: number[]
}

const ERROR_LITERALS = ['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A', '#SPILL!', '#CALC!', '#GETTING_DATA', '#CONNECT!', '#BLOCKED!', '#BUSY!']

const isLetter = (c: number) => (c >= 65 && c <= 90) || (c >= 97 && c <= 122)
const isDigit = (c: number) => c >= 48 && c <= 57
/** Tokenizer WORD_CHAR: [A-Za-z0-9_.\\?¡-￿] */
const isWordChar = (c: number) => isLetter(c) || isDigit(c) || c === 95 || c === 46 || c === 92 || c === 63 || c >= 0xa1
/** Tokenizer NAME_START: [A-Za-z_\\¡-￿] */
const isNameStart = (c: number) => isLetter(c) || c === 95 || c === 92 || c >= 0xa1

interface Cell {
  end: number
  row: number
  col: number
  absRow: boolean
  absCol: boolean
}

/** CELL_RE (`$?[A-Za-z]{1,3}$?[0-9]{1,7}`) plus the sheet bounds, like matchCellLoose. */
function cellAt(s: string, i: number): Cell | null {
  let p = i
  const absCol = s.charCodeAt(p) === 36
  if (absCol) p++
  let col = 0
  const l0 = p
  while (p - l0 < 3 && isLetter(s.charCodeAt(p))) col = col * 26 + ((s.charCodeAt(p++) & ~32) - 64)
  if (p === l0) return null
  const absRow = s.charCodeAt(p) === 36
  if (absRow) p++
  let row = 0
  const d0 = p
  while (p - d0 < 7 && isDigit(s.charCodeAt(p))) row = row * 10 + (s.charCodeAt(p++) - 48)
  if (p === d0) return null
  col -= 1
  row -= 1
  if (col < 0 || col >= MAX_COLS || row < 0 || row >= MAX_ROWS) return null
  return { end: p, row, col, absRow, absCol }
}

/** matchCell's "is a complete cell reference" test on the character after it. */
function strictEnd(s: string, end: number): boolean {
  if (end >= s.length) return true
  const c = s.charCodeAt(end)
  return !(isWordChar(c) || c === 40 || c === 91 || c === 33)
}

/** Shape of `formula` (no leading "="), or null when it uses anything outside the fast subset. */
/**
 * Sheet prefix (`Name!` or `'Quoted name'!`) at i: the sheet name and the index after the '!'.
 * Null when there is none (or a 3D `A:B!` form).
 */
function sheetPrefixAt(s: string, i: number): { name: string; end: number } | null {
  const n = s.length
  if (s.charCodeAt(i) === 39) {
    let j = i + 1
    let name = ''
    for (;;) {
      if (j >= n) return null
      const c = s.charCodeAt(j)
      if (c === 39) {
        if (s.charCodeAt(j + 1) === 39) {
          name += "'"
          j += 2
          continue
        }
        break
      }
      name += s[j]
      j++
    }
    if (s.charCodeAt(j + 1) !== 33 || !name) return null
    return { name, end: j + 2 }
  }
  if (!isNameStart(s.charCodeAt(i))) return null
  let k = i + 1
  while (k < n && isWordChar(s.charCodeAt(k))) k++
  if (s.charCodeAt(k) !== 33) return null
  return { name: s.slice(i, k), end: k + 1 }
}

/**
 * Shape of `formula` (no leading "="), or null when it uses anything outside the fast subset. With
 * `sheets`, references may carry a sheet prefix (RefInfo.sheet): only formula groups use those.
 */
export function scanShape(formula: string, sheets = false): Shape | null {
  const s = formula
  const n = s.length
  let key = ''
  let lit = 0 // start of pending literal text
  const refs: RefInfo[] = []
  const spans: number[] = []
  // previous significant token, for the tokenizer's '#' rule (spill operator after ref/close/name)
  let prev: 'ref' | 'close' | 'name' | 'other' | null = null
  let i = 0
  while (i < n) {
    const c = s.charCodeAt(i)
    // whitespace
    if (c === 32 || c === 10 || c === 13 || c === 9) {
      while (i < n && (s.charCodeAt(i) === 32 || s.charCodeAt(i) === 10 || s.charCodeAt(i) === 13 || s.charCodeAt(i) === 9)) i++
      prev = 'other'
      continue
    }
    // string literal
    if (c === 34) {
      let j = i + 1
      for (;;) {
        if (j >= n) return null // unterminated
        if (s.charCodeAt(j) === 34) {
          if (s.charCodeAt(j + 1) === 34) {
            j += 2
            continue
          }
          j++
          break
        }
        j++
      }
      i = j
      prev = 'other'
      continue
    }
    if (c === 35) {
      // '#': error literal, or the spill operator after a ref / ')' / name
      const upper = s.slice(i, i + 14).toUpperCase()
      const errLit = ERROR_LITERALS.find((e) => upper.startsWith(e))
      if ((prev === 'ref' || prev === 'close' || prev === 'name') && !errLit) {
        i++
        prev = 'other'
        continue
      }
      if (!errLit) return null
      i += errLit.length
      prev = 'other'
      continue
    }
    // numbers (a ':' after one would be a row range: unsupported)
    if (isDigit(c) || (c === 46 && isDigit(s.charCodeAt(i + 1)))) {
      let j = i
      while (j < n && isDigit(s.charCodeAt(j))) j++
      if (s.charCodeAt(j) === 46) {
        j++
        while (j < n && isDigit(s.charCodeAt(j))) j++
      }
      const e = s.charCodeAt(j)
      if (e === 101 || e === 69) {
        let k = j + 1
        if (s.charCodeAt(k) === 43 || s.charCodeAt(k) === 45) k++
        if (isDigit(s.charCodeAt(k))) {
          while (k < n && isDigit(s.charCodeAt(k))) k++
          j = k
        }
      }
      const after = s.charCodeAt(j)
      if (after === 58 || after === 33 || (after === 46 && s.charCodeAt(j + 1) === 58)) return null
      // "2024!A1"-style digit sheet names and other digit-led words go through the tokenizer
      if (j < n && (isWordChar(after) || after === 36)) return null
      i = j
      prev = 'other'
      continue
    }
    // sheet-qualified references (groups only)
    if (sheets && (c === 39 || isNameStart(c))) {
      const sp = sheetPrefixAt(s, i)
      if (sp) {
        const a = cellAt(s, sp.end)
        if (!a) return null
        let b: Cell | null = null
        if (s.charCodeAt(a.end) === 58) {
          b = s.charCodeAt(a.end + 1) === 46 ? null : cellAt(s, a.end + 1)
          if (!b) return null
        }
        const e = b ? b.end : a.end
        if (!strictEnd(s, e)) return null
        if (b) {
          const swapR = b.row < a.row
          const swapC = b.col < a.col
          refs.push({
            kind: 'range',
            sheet: sp.name,
            r1: swapR ? b.row : a.row,
            r2: swapR ? a.row : b.row,
            c1: swapC ? b.col : a.col,
            c2: swapC ? a.col : b.col,
            ar1: swapR ? b.absRow : a.absRow,
            ar2: swapR ? a.absRow : b.absRow,
            ac1: swapC ? b.absCol : a.absCol,
            ac2: swapC ? a.absCol : b.absCol
          })
        } else refs.push({ kind: 'cell', sheet: sp.name, r1: a.row, r2: a.row, c1: a.col, c2: a.col, ar1: a.absRow, ar2: a.absRow, ac1: a.absCol, ac2: a.absCol })
        key += s.slice(lit, i) + (b ? '\u0002' : '\u0001')
        spans.push(i, e)
        i = lit = e
        prev = 'ref'
        continue
      }
    }
    // references and identifiers
    if (c === 36 || isNameStart(c)) {
      const a = cellAt(s, i)
      if (a) {
        const ac = s.charCodeAt(a.end)
        if (ac === 58) {
          // cell:cell range (a trailing-trim ":." or anything else after ':' is unsupported)
          const b = s.charCodeAt(a.end + 1) === 46 ? null : cellAt(s, a.end + 1)
          if (!b || !strictEnd(s, b.end)) return null
          const swapR = b.row < a.row
          const swapC = b.col < a.col
          refs.push({
            kind: 'range',
            r1: swapR ? b.row : a.row,
            r2: swapR ? a.row : b.row,
            c1: swapC ? b.col : a.col,
            c2: swapC ? a.col : b.col,
            ar1: swapR ? b.absRow : a.absRow,
            ar2: swapR ? a.absRow : b.absRow,
            ac1: swapC ? b.absCol : a.absCol,
            ac2: swapC ? a.absCol : b.absCol
          })
          key += s.slice(lit, i) + '\u0002'
          spans.push(i, b.end)
          i = lit = b.end
          prev = 'ref'
          continue
        }
        if (ac === 46 && s.charCodeAt(a.end + 1) === 58) return null // leading-trim range
        if (strictEnd(s, a.end)) {
          refs.push({ kind: 'cell', r1: a.row, r2: a.row, c1: a.col, c2: a.col, ar1: a.absRow, ar2: a.absRow, ac1: a.absCol, ac2: a.absCol })
          key += s.slice(lit, i) + '\u0001'
          spans.push(i, a.end)
          i = lit = a.end
          prev = 'ref'
          continue
        }
      }
      if (c === 36) return null // a stray '$' (or $A:$B / $1:$2): tokenizer path
      // name / function / boolean
      let k = i + 1
      while (k < n && isWordChar(s.charCodeAt(k))) k++
      const next = s.charCodeAt(k)
      // sheet prefixes (Sheet1!, Sheet1:Sheet3!), structured refs (Table1[...]) and whole columns (A:B)
      if (next === 33 || next === 91 || next === 58) return null
      const upper = k - i === 4 || k - i === 5 ? s.slice(i, k).toUpperCase() : ''
      // functions and TRUE/FALSE are not 'name' tokens for the '#' rule
      prev = next === 40 || upper === 'TRUE' || upper === 'FALSE' ? 'other' : 'name'
      i = k
      continue
    }
    // operators & punctuation
    switch (c) {
      case 43: // + - * / ^ & = < > % @
      case 45:
      case 42:
      case 47:
      case 94:
      case 38:
      case 61:
      case 60:
      case 62:
      case 37:
      case 64:
      case 40: // (
      case 44: // ,
      case 59: // ;
      case 123: // {
      case 125: // }
        i++
        prev = 'other'
        continue
      case 41: // )
        i++
        prev = 'close'
        continue
      default:
        // ':' outside a cell range, '!', quotes, brackets and anything unexpected
        return null
    }
  }
  return { key: key + s.slice(lit), refs, spans }
}

// ---------------------------------------------------------------------------
// Shape templates: parse once per shape, then substitute the references
// ---------------------------------------------------------------------------

/** Shape key -> template AST (null: the shape failed verification or does not parse). */
const templates = new Map<string, Node | null>()

function sameRef(a: RefInfo, b: RefInfo): boolean {
  return (
    a.sheet === b.sheet &&
    a.sheet2 === undefined &&
    b.sheet2 === undefined &&
    a.trim === b.trim &&
    sameRefPlain(a, b)
  )
}

function sameRefPlain(a: RefInfo, b: RefInfo): boolean {
  return (
    a.kind === b.kind &&
    a.r1 === b.r1 &&
    a.r2 === b.r2 &&
    a.c1 === b.c1 &&
    a.c2 === b.c2 &&
    a.ar1 === b.ar1 &&
    a.ar2 === b.ar2 &&
    a.ac1 === b.ac1 &&
    a.ac2 === b.ac2 &&
    a.trim === undefined
  )
}

/** Reference nodes in the order `instantiate` substitutes them (source order). */
function collectRefs(node: Node, out: RefInfo[]): void {
  switch (node.type) {
    case 'ref':
      out.push(node.ref)
      return
    case 'func':
      for (const a of node.args) collectRefs(a, out)
      return
    case 'call':
      collectRefs(node.callee, out)
      for (const a of node.args) collectRefs(a, out)
      return
    case 'unary':
    case 'postfix':
    case 'spill':
      collectRefs(node.arg, out)
      return
    case 'bin':
      collectRefs(node.left, out)
      collectRefs(node.right, out)
      return
    case 'union':
      for (const a of node.items) collectRefs(a, out)
      return
  }
}

/** Copy of `node` with its reference nodes replaced, in order, by `refs` (ref-free subtrees are shared). */
function instantiate(node: Node, refs: RefInfo[], at: { i: number }): Node {
  switch (node.type) {
    case 'ref':
      return { ...node, ref: refs[at.i++] }
    case 'func': {
      const args = list(node.args, refs, at)
      return args === node.args ? node : { ...node, args }
    }
    case 'call': {
      const callee = instantiate(node.callee, refs, at)
      const args = list(node.args, refs, at)
      return callee === node.callee && args === node.args ? node : { ...node, callee, args }
    }
    case 'unary':
    case 'postfix':
    case 'spill': {
      const arg = instantiate(node.arg, refs, at)
      return arg === node.arg ? node : ({ ...node, arg } as Node)
    }
    case 'bin': {
      const left = instantiate(node.left, refs, at)
      const right = instantiate(node.right, refs, at)
      return left === node.left && right === node.right ? node : { ...node, left, right }
    }
    case 'union': {
      const items = list(node.items, refs, at)
      return items === node.items ? node : { ...node, items }
    }
    default:
      return node
  }
}

function list(nodes: Node[], refs: RefInfo[], at: { i: number }): Node[] {
  let out: Node[] | null = null
  for (let k = 0; k < nodes.length; k++) {
    const x = instantiate(nodes[k], refs, at)
    if (x !== nodes[k] && !out) out = nodes.slice(0, k)
    if (out) out.push(x)
  }
  return out ?? nodes
}

/**
 * Parse `formula` like parseFormula (throws FormulaSyntaxError), sharing one parse per shape.
 * Source offsets in the returned AST are the template's: only the engine's evaluation trees use
 * this, and evaluation never reads offsets.
 */
export function parseShaped(formula: string, shape: Shape | null = scanShape(formula)): Node {
  if (!shape) return parseFormula(formula)
  const t = shapeTemplate(formula, shape)
  if (t === null) return parseFormula(formula)
  return instantiateShape(t, shape)
}

/** The shape's AST with its references substituted from `shape` (`t` from shapeTemplate). */
export function instantiateShape(t: Node, shape: Shape): Node {
  return shape.refs.length ? instantiate(t, shape.refs, { i: 0 }) : t
}

/**
 * The verified template AST shared by every formula of this shape (creating it from `formula`),
 * or null when the shape is not cacheable (scan disagrees with the parser, or a syntax error).
 */
export function shapeTemplate(formula: string, shape: Shape): Node | null {
  let t = templates.get(shape.key)
  if (t === undefined) {
    t = null
    try {
      const ast = parseFormula(formula)
      const found: RefInfo[] = []
      collectRefs(ast, found)
      if (found.length === shape.refs.length && found.every((r, k) => sameRef(r, shape.refs[k]))) t = ast
    } catch {
      t = null
    }
    if (templates.size > 20_000) templates.clear()
    templates.set(shape.key, t)
  }
  return t
}

/** True when `shape` has a verified template (its scan is known to agree with the tokenizer). */
export function isVerifiedShape(shape: Shape): boolean {
  return !!templates.get(shape.key)
}
