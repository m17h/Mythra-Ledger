/** Lookup & Reference functions (dynamic-array functions live in array.ts). */
import { MAX_COLS, MAX_ROWS } from '../../model/address'
import type { Node } from '../parser'
import { tryParse } from '../parser'
import type { Ctx } from '../evaluator'
import { colLetters } from '../tokenizer'
import { define } from './registry'
import { compileRegex } from './regex'
import { showLinks } from '../../links/text'
import { localFormula } from '../../locale/formulaText'
import { userRegion } from '../../locale/region'
import { pivotAt, pivotLookup } from '../../pivot/getPivotData'
import {
  ERR,
  isErr,
  Matrix,
  RefValue,
  approxSearchAsc,
  bool,
  boolOr,
  dims,
  exactMatcher,
  int,
  intOr,
  lookupCompare,
  num,
  perCell,
  searchDesc,
  sheetPrefix,
  str,
  toGrid,
  type Area,
  type Grid,
  type Scalar,
  type Value
} from './helpers'

const C = 'Lookup & Reference'

/** 1-D view over a single row or column of a grid. */
interface Vec {
  /** Backing reference area (enables the engine's exact-match index). */
  area?: Area
  length: number
  scan: number
  get(i: number): Scalar
}

function vecOf(g: Grid, horizontal: boolean, index = 0): Vec {
  const a = g.area
  if (horizontal) {
    const area = a && { sheetId: a.sheetId, r1: a.r1 + index, r2: a.r1 + index, c1: a.c1, c2: a.c2 }
    return { area, length: g.cols, scan: g.scanCols, get: (i) => g.get(index, i) }
  }
  const area = a && { sheetId: a.sheetId, r1: a.r1, r2: a.r2, c1: a.c1 + index, c2: a.c1 + index }
  return { area, length: g.rows, scan: g.scanRows, get: (i) => g.get(i, index) }
}

function toArray(vec: Vec): Scalar[] {
  const out: Scalar[] = new Array(vec.scan)
  for (let i = 0; i < vec.scan; i++) out[i] = vec.get(i)
  return out
}

function findExact(vec: Vec, target: Scalar, wild: boolean, ctx: Ctx, reverse = false): number {
  // fast path: cached hash index over the referenced row/column
  const host = ctx.host
  if (vec.area && host.exactMatch && target !== null && vec.scan >= 16 && !(wild && typeof target === 'string' && /[*?~]/.test(target))) {
    return host.exactMatch(vec.area, target, reverse)
  }
  const m = exactMatcher(target, wild)
  const n = vec.scan
  if (reverse) {
    for (let i = n - 1; i >= 0; i--) if (m(vec.get(i))) return i
  } else {
    for (let i = 0; i < n; i++) if (m(vec.get(i))) return i
  }
  if (target === null && vec.length > vec.scan) return reverse ? vec.length - 1 : vec.scan
  return -1
}

/** Excel MATCH type 1 / VLOOKUP TRUE semantics. */
function findApprox(vec: Vec, target: Scalar, descending = false): number {
  const view = { length: vec.scan, get: vec.get }
  return descending ? searchDesc(view, target) : approxSearchAsc(view, target)
}

/** XLOOKUP/XMATCH core. Returns index or -1. */
function xfind(vec: Vec, target: Scalar, matchMode: number, searchMode: number, ctx: Ctx): number {
  if (![0, -1, 1, 2, 3].includes(matchMode)) throw ERR.VALUE
  if (![1, -1, 2, -2].includes(searchMode)) throw ERR.VALUE
  if (searchMode === 2 || searchMode === -2) {
    // wildcards and expressions cannot be searched for in this way
    if (matchMode > 1) throw ERR.VALUE
    const arr = vec.area && ctx.host.lookupValues && vec.scan >= 16 ? ctx.host.lookupValues(vec.area, vec.scan) : toArray(vec)
    const desc = searchMode === -2
    // binary search for exact / next
    let lo = 0
    let hi = arr.length
    let below = -1
    let above = -1
    while (lo < hi) {
      const mid = (lo + hi) >> 1
      const c = lookupCompare(arr[mid], target)
      if (c === 0) {
        // of equal values next to each other the first, or the last when searching in descending order
        const step = desc ? 1 : -1
        let at = mid
        while (at + step >= 0 && at + step < arr.length && lookupCompare(arr[at + step], target) === 0) at += step
        return at
      }
      if (c < 0) below = mid
      if (c > 0) above = mid
      if (!isNaN(c) && c < 0 !== desc) lo = mid + 1
      else hi = mid
    }
    return matchMode === -1 ? below : matchMode === 1 ? above : -1
  }
  const reverse = searchMode === -1
  if (matchMode === 0 || matchMode === 2) return findExact(vec, target, matchMode === 2, ctx, reverse)
  const n = vec.scan
  if (matchMode === 3) {
    const { re } = compileRegex(str(target), false)
    for (let k = 0; k < n; k++) {
      const i = reverse ? n - 1 - k : k
      const v = vec.get(i)
      if (v !== null && !isErr(v) && str(v).search(re) >= 0) return i
    }
    return -1
  }
  // exact or next smaller/larger by linear scan
  let best = -1
  let bestVal: Scalar = null
  for (let k = 0; k < n; k++) {
    const i = reverse ? n - 1 - k : k
    const v = vec.get(i)
    const c = lookupCompare(v, target)
    if (isNaN(c)) continue
    if (c === 0) return i
    if (matchMode === -1 && c < 0 && (best < 0 || lookupCompare(v, bestVal) > 0)) {
      best = i
      bestVal = v
    }
    if (matchMode === 1 && c > 0 && (best < 0 || lookupCompare(v, bestVal) < 0)) {
      best = i
      bestVal = v
    }
  }
  return best
}

/** The table of VLOOKUP, HLOOKUP or MATCH: a single value is none (a text #VALUE!, else #N/A). */
function tableOf(v: Value, ctx: Ctx): Grid {
  if (isErr(v)) throw v
  if (!(v instanceof RefValue || v instanceof Matrix)) throw typeof v === 'string' ? ERR.VALUE : ERR.NA
  return toGrid(v, ctx)
}

/** The array of XLOOKUP, XMATCH or LOOKUP: one row or column. */
function vectorOf(v: Value | undefined, ctx: Ctx): { vec: Vec; horizontal: boolean } {
  if (isErr(v)) throw v
  if (v === undefined) throw ERR.VALUE
  const g = toGrid(v, ctx)
  if (g.rows !== 1 && g.cols !== 1) throw ERR.VALUE
  return { vec: vecOf(g, g.rows === 1), horizontal: g.rows === 1 }
}

function subRef(v: Value, r1: number, c1: number, r2: number, c2: number, ctx: Ctx): Value {
  if (v instanceof RefValue) {
    const a = v.areas[0]
    return new RefValue([{ sheetId: a.sheetId, r1: a.r1 + r1, c1: a.c1 + c1, r2: a.r1 + r2, c2: a.c1 + c2 }])
  }
  const m = ctx.matrix(v)
  if (r1 === r2 && c1 === c2) return m.get(r1, c1)
  return Matrix.build(r2 - r1 + 1, c2 - c1 + 1, (r, c) => m.get(r1 + r, c1 + c))
}

/** Convert R1C1 reference text (relative to row/col) to A1 text. */
function r1c1ToA1(text: string, row: number, col: number): string | null {
  const bang = text.lastIndexOf('!')
  const prefix = bang >= 0 ? text.slice(0, bang + 1) : ''
  const body = bang >= 0 ? text.slice(bang + 1) : text
  const part = (p: string): string | null => {
    const m = /^R(\[-?\d+\]|\d+)?C(\[-?\d+\]|\d+)?$/i.exec(p.trim())
    if (m) {
      const rr = m[1] === undefined ? row : m[1].startsWith('[') ? row + parseInt(m[1].slice(1, -1), 10) : parseInt(m[1], 10) - 1
      const cc = m[2] === undefined ? col : m[2].startsWith('[') ? col + parseInt(m[2].slice(1, -1), 10) : parseInt(m[2], 10) - 1
      if (rr < 0 || cc < 0 || rr >= MAX_ROWS || cc >= MAX_COLS) return null
      const absR = m[1] !== undefined && !m[1].startsWith('[')
      const absC = m[2] !== undefined && !m[2].startsWith('[')
      return `${absC ? '$' : ''}${colLetters(cc)}${absR ? '$' : ''}${rr + 1}`
    }
    const rm = /^R(\[-?\d+\]|\d+)?$/i.exec(p.trim())
    if (rm) {
      const rr = rm[1] === undefined ? row : rm[1].startsWith('[') ? row + parseInt(rm[1].slice(1, -1), 10) : parseInt(rm[1], 10) - 1
      return rr < 0 || rr >= MAX_ROWS ? null : `${rr + 1}:${rr + 1}`
    }
    const cm = /^C(\[-?\d+\]|\d+)?$/i.exec(p.trim())
    if (cm) {
      const cc = cm[1] === undefined ? col : cm[1].startsWith('[') ? col + parseInt(cm[1].slice(1, -1), 10) : parseInt(cm[1], 10) - 1
      return cc < 0 || cc >= MAX_COLS ? null : `${colLetters(cc)}:${colLetters(cc)}`
    }
    return null
  }
  const pieces = body.split(':')
  if (pieces.length > 2) return null
  const conv = pieces.map(part)
  if (conv.some((x) => x === null)) return null
  if (conv.length === 2 && conv[0]!.includes(':')) {
    // R1:R3 style
    return prefix + conv[0]!.split(':')[0] + ':' + conv[1]!.split(':')[0]
  }
  return prefix + conv.join(':')
}

function isRefNode(n: Node): boolean {
  switch (n.type) {
    case 'ref':
    case 'name':
    case 'struct':
    case 'spill':
    case 'union':
      return true
    case 'bin':
      return n.op === ':' || n.op === ' '
    case 'func':
      return ['OFFSET', 'INDEX', 'INDIRECT', 'CHOOSE', 'IF', 'XLOOKUP'].includes(n.name)
  }
  return false
}

define(C, [
  {
    name: 'VLOOKUP',
    sig: 'VLOOKUP(lookup_value, table_array, col_index_num, [range_lookup])',
    desc: 'Looks for a value in the leftmost column of a table, and then returns a value in the same row from a column you specify. By default, the table must be sorted in an ascending order.',
    kinds: 'vavv',
    fn: ([lv, table, ci, rl], ctx) => {
      const g = tableOf(table, ctx)
      const col = Math.trunc(num(ci))
      const exact = rl !== undefined && !bool(rl)
      const first = vecOf(g, false, 0)
      const r = exact ? findExact(first, lv ?? 0, true, ctx) : findApprox(first, lv ?? 0)
      if (r < 0) throw ERR.NA
      if (col < 1) throw ERR.VALUE
      if (col > g.cols) throw ERR.REF
      return g.get(r, col - 1)
    }
  },
  {
    name: 'HLOOKUP',
    sig: 'HLOOKUP(lookup_value, table_array, row_index_num, [range_lookup])',
    desc: 'Looks for a value in the top row of a table or array of values and returns the value in the same column from a row you specify.',
    kinds: 'vavv',
    fn: ([lv, table, ri, rl], ctx) => {
      const g = tableOf(table, ctx)
      const row = Math.trunc(num(ri))
      const exact = rl !== undefined && !bool(rl)
      const first = vecOf(g, true, 0)
      const c = exact ? findExact(first, lv ?? 0, true, ctx) : findApprox(first, lv ?? 0)
      if (c < 0) throw ERR.NA
      if (row < 1) throw ERR.VALUE
      if (row > g.rows) throw ERR.REF
      return g.get(row - 1, c)
    }
  },
  {
    name: 'MATCH',
    sig: 'MATCH(lookup_value, lookup_array, [match_type])',
    desc: 'Returns the relative position of an item in an array that matches a specified value in a specified order.',
    kinds: 'vav',
    fn: ([lv, arr, mt], ctx) => {
      const g = tableOf(arr, ctx)
      if (g.rows !== 1 && g.cols !== 1) throw ERR.NA
      const vec = vecOf(g, g.rows === 1)
      const type = intOr(mt, 1)
      const target = lv ?? 0
      const i = type === 0 ? findExact(vec, target, true, ctx) : findApprox(vec, target, type < 0)
      if (i < 0) throw ERR.NA
      return i + 1
    }
  },
  {
    name: 'XLOOKUP',
    sig: 'XLOOKUP(lookup_value, lookup_array, return_array, [if_not_found], [match_mode], [search_mode])',
    desc: 'Searches a range or an array for a match and returns the corresponding item from a second range or array. By default, an exact match is used.',
    kinds: 'vbbboo',
    fn: ([lv, la, ra, nf, mm, sm], ctx) => {
      const { vec, horizontal } = vectorOf(la, ctx)
      if (isErr(ra)) throw ra
      if (ra === undefined) throw ERR.VALUE
      const rd = dims(ra, ctx)
      if ((horizontal ? rd.cols : rd.rows) !== vec.length) throw ERR.VALUE
      const i = xfind(vec, lv, intOr(mm, 0), intOr(sm, 1), ctx)
      if (i < 0) return nf ?? ERR.NA
      return horizontal ? subRef(ra, 0, i, rd.rows - 1, i, ctx) : subRef(ra, i, 0, i, rd.cols - 1, ctx)
    }
  },
  {
    name: 'XMATCH',
    sig: 'XMATCH(lookup_value, lookup_array, [match_mode], [search_mode])',
    desc: 'Returns the relative position of an item in an array. By default, an exact match is required.',
    kinds: 'vboo',
    fn: ([lv, la, mm, sm], ctx) => {
      const { vec } = vectorOf(la, ctx)
      const i = xfind(vec, lv, intOr(mm, 0), intOr(sm, 1), ctx)
      if (i < 0) throw ERR.NA
      return i + 1
    }
  },
  {
    name: 'LOOKUP',
    sig: 'LOOKUP(lookup_value, lookup_vector, [result_vector])',
    desc: 'Looks up a value either from a one-row or one-column range or from an array.',
    kinds: 'vbb',
    fn: ([lv, ...rest], ctx) => {
      const [lvec, rvec] = rest
      if (isErr(lvec)) throw lvec
      if (lvec === undefined) throw ERR.VALUE
      const g = toGrid(lvec, ctx)
      const horizontal = g.cols > g.rows
      const i = findApprox(vecOf(g, horizontal, 0), lv)
      if (i < 0) throw ERR.NA
      if (rest.length < 2) return horizontal ? g.get(g.rows - 1, i) : g.get(i, g.cols - 1)
      if (isErr(rvec)) throw rvec
      if (rvec === undefined) throw ERR.VALUE
      const rg = toGrid(rvec, ctx)
      if (rg.rows === 1) return i < rg.cols ? rg.get(0, i) : rvec instanceof RefValue ? subRef(rvec, 0, i, 0, i, ctx) : ERR.NA
      if (rg.cols === 1) return i < rg.rows ? rg.get(i, 0) : rvec instanceof RefValue ? subRef(rvec, i, 0, i, 0, ctx) : ERR.NA
      throw ERR.NA
    }
  },
  {
    name: 'INDEX',
    sig: 'INDEX(array, row_num, [column_num], [area_num])',
    desc: 'Returns a value or reference of the cell at the intersection of a particular row and column, in a given range.',
    kinds: 'bvvv',
    fn: ([arr, rn, cn, an], ctx) => {
      if (isErr(arr)) throw arr
      if (arr === undefined) throw ERR.VALUE
      let target: Value = arr
      const k = intOr(an, 1)
      if (k < 1) throw ERR.VALUE
      if (k > (arr instanceof RefValue ? arr.areas.length : 1)) throw ERR.REF
      if (arr instanceof RefValue && arr.areas.length > 1) target = new RefValue([arr.areas[k - 1]])
      const d = dims(target, ctx)
      // A range of several rows and columns needs both; in an array one number is a row.
      if (cn === undefined && d.rows > 1 && d.cols > 1 && target instanceof RefValue) throw ERR.REF
      let r = rn === undefined || rn === null ? 0 : Math.trunc(num(rn))
      let c = cn === undefined || cn === null ? 0 : Math.trunc(num(cn))
      if (r < 0 || c < 0) throw ERR.VALUE
      if (cn === undefined && d.rows === 1 && d.cols > 1) {
        // single row: the one index addresses columns
        c = r
        r = 1
      } else if (cn === undefined && d.cols === 1) c = 1
      if (r > d.rows || c > d.cols) throw ERR.REF
      const r1 = r === 0 ? 0 : r - 1
      const r2 = r === 0 ? d.rows - 1 : r - 1
      const c1 = c === 0 ? 0 : c - 1
      const c2 = c === 0 ? d.cols - 1 : c - 1
      return subRef(target, r1, c1, r2, c2, ctx)
    }
  },
  {
    name: 'OFFSET',
    sig: 'OFFSET(reference, rows, cols, [height], [width])',
    desc: 'Returns a reference to a range that is a given number of rows and columns from a given reference.',
    kinds: 'rvvvv',
    volatile: true,
    refOnly: true,
    fn: ([ref, rows, cols, h, w]) => {
      const a = (ref as RefValue).areas[0]
      if ((ref as RefValue).areas.length > 1) throw ERR.VALUE
      const height = h === undefined || h === null ? a.r2 - a.r1 + 1 : Math.trunc(num(h))
      const width = w === undefined || w === null ? a.c2 - a.c1 + 1 : Math.trunc(num(w))
      if (height === 0 || width === 0) throw ERR.REF
      let r1 = a.r1 + Math.trunc(num(rows))
      let c1 = a.c1 + Math.trunc(num(cols))
      let r2 = r1 + height - (height > 0 ? 1 : -1)
      let c2 = c1 + width - (width > 0 ? 1 : -1)
      if (r2 < r1) [r1, r2] = [r2, r1]
      if (c2 < c1) [c1, c2] = [c2, c1]
      if (r1 < 0 || c1 < 0 || r2 >= MAX_ROWS || c2 >= MAX_COLS) throw ERR.REF
      return new RefValue([{ sheetId: a.sheetId, r1, c1, r2, c2 }])
    }
  },
  {
    name: 'INDIRECT',
    sig: 'INDIRECT(ref_text, [a1])',
    desc: 'Returns the reference specified by a text string.',
    volatile: true,
    fn: ([t, a1], ctx) => {
      let text = str(t).trim()
      if (text.startsWith('=')) text = text.slice(1)
      if (!text) throw ERR.REF
      if (!boolOr(a1, true)) {
        const conv = r1c1ToA1(text, ctx.row, ctx.col)
        if (!conv) throw ERR.REF
        text = conv
      }
      const p = tryParse(text)
      if (!p.ast || !isRefNode(p.ast)) throw ERR.REF
      // Text cannot reach into another workbook (Excel: only while that one is open).
      if (/'?\[[^\]]*\][^\[\]]*!/.test(text)) throw ERR.REF
      const v = ctx.eval(p.ast)
      if (v instanceof RefValue) return v
      if (isErr(v)) return v.code === '#NAME?' ? ERR.REF : v
      throw ERR.REF
    }
  },
  {
    name: 'ROW',
    sig: 'ROW([reference])',
    desc: 'Returns the row number of a reference.',
    kinds: 'r',
    refOnly: true,
    fn: ([ref], ctx) => {
      if (ref === undefined) return ctx.row + 1
      const a = (ref as RefValue).areas[0]
      if (a.r1 === a.r2) return a.r1 + 1
      return Matrix.build(a.r2 - a.r1 + 1, 1, (r) => a.r1 + r + 1)
    }
  },
  {
    name: 'COLUMN',
    sig: 'COLUMN([reference])',
    desc: 'Returns the column number of a reference.',
    kinds: 'r',
    refOnly: true,
    fn: ([ref], ctx) => {
      if (ref === undefined) return ctx.col + 1
      const a = (ref as RefValue).areas[0]
      if (a.c1 === a.c2) return a.c1 + 1
      return Matrix.build(1, a.c2 - a.c1 + 1, (_r, c) => a.c1 + c + 1)
    }
  },
  {
    name: 'ROWS',
    sig: 'ROWS(array)',
    desc: 'Returns the number of rows in a reference or array.',
    kinds: 'a',
    refOnly: true,
    fn: ([a], ctx) => {
      if (isErr(a)) return a
      return dims(a, ctx).rows
    }
  },
  {
    name: 'COLUMNS',
    sig: 'COLUMNS(array)',
    desc: 'Returns the number of columns in an array or reference.',
    kinds: 'a',
    refOnly: true,
    fn: ([a], ctx) => {
      if (isErr(a)) return a
      return dims(a, ctx).cols
    }
  },
  {
    name: 'AREAS',
    sig: 'AREAS(reference)',
    desc: 'Returns the number of areas in a reference. An area is a range of contiguous cells or a single cell.',
    kinds: 'r',
    refOnly: true,
    fn: ([r]) => (r as RefValue).areas.length
  },
  {
    name: 'ADDRESS',
    sig: 'ADDRESS(row_num, column_num, [abs_num], [a1], [sheet_text])',
    desc: 'Creates a cell reference as text, given specified row and column numbers.',
    kinds: 'vvooo',
    fn: ([rn, cn, ab, a1, sh]) => {
      const r = Math.trunc(num(rn))
      const c = Math.trunc(num(cn))
      const abs = intOr(ab, 1)
      const isA1 = boolOr(a1, true)
      if (r < 1 || c < 1 || r > MAX_ROWS || c > MAX_COLS || abs < 1 || abs > 4) throw ERR.VALUE
      let ref: string
      if (isA1) {
        const ar = abs === 1 || abs === 2
        const ac = abs === 1 || abs === 3
        ref = `${ac ? '$' : ''}${colLetters(c - 1)}${ar ? '$' : ''}${r}`
      } else {
        const ar = abs === 1 || abs === 2
        const ac = abs === 1 || abs === 3
        ref = `R${ar ? r : `[${r}]`}C${ac ? c : `[${c}]`}`
      }
      if (sh !== undefined) {
        const name = str(sh)
        // An empty name leaves the "!".
        ref = `${name && sheetPrefix(name)}!${ref}`
      }
      return ref
    }
  },
  {
    name: 'TRANSPOSE',
    sig: 'TRANSPOSE(array)',
    desc: 'Converts a vertical range of cells to a horizontal range, or vice versa.',
    kinds: 'a',
    fn: ([a], ctx) => ctx.matrix(a).transpose()
  },
  {
    name: 'CHOOSE',
    sig: 'CHOOSE(index_num, value1, [value2], ...)',
    desc: 'Chooses a value or action to perform from a list of values, based on an index number.',
    kinds: 'l',
    fn: (args: Node[], ctx) => {
      const iv = ctx.eval(args[0])
      const idx = iv instanceof RefValue && !iv.isCell ? ctx.matrix(iv) : iv instanceof Matrix ? iv : ctx.scalar(iv)
      const pickOne = (x: Scalar): Value => {
        if (isErr(x)) return x
        const k = Math.trunc(num(x))
        if (k < 1 || k >= args.length) return ERR.VALUE
        return ctx.eval(args[k])
      }
      if (idx instanceof Matrix) {
        // Each position from the choice of that position: CHOOSE({1,2},C1:C9,A1:A9) puts two columns side by side.
        const choices = new Map<number, Scalar | Matrix>()
        const of = (x: Scalar): Scalar | Matrix => {
          try {
            const k = isErr(x) ? 0 : Math.trunc(num(x))
            if (!choices.has(k)) {
              const v = pickOne(x)
              if (k < 1 || k >= args.length) return ctx.scalar(v)
              choices.set(k, v instanceof RefValue || v instanceof Matrix ? ctx.matrix(v) : ctx.scalar(v))
            }
            return choices.get(k)!
          } catch (e) {
            if (isErr(e)) return e
            throw e
          }
        }
        const picked = idx.data.map(of)
        const size = (d: 'rows' | 'cols') => Math.max(idx[d], ...picked.map((v) => (v instanceof Matrix ? v[d] : 1)))
        const within = (m: Matrix, r: number, c: number): Scalar | undefined => m.get(m.rows === 1 ? 0 : r, m.cols === 1 ? 0 : c)
        const at = idx.map((_, r, c) => r * idx.cols + c)
        return Matrix.build(size('rows'), size('cols'), (r, c) => {
          const i = (idx.rows === 1 || r < idx.rows) && (idx.cols === 1 || c < idx.cols) ? within(at, r, c) : undefined
          if (i === undefined) return ERR.NA
          const v = picked[i as number]
          if (!(v instanceof Matrix)) return v
          if ((v.rows > 1 && r >= v.rows) || (v.cols > 1 && c >= v.cols)) return ERR.NA
          return within(v, r, c) ?? null
        })
      }
      return pickOne(idx)
    }
  },
  {
    name: 'FORMULATEXT',
    sig: 'FORMULATEXT(reference)',
    desc: 'Returns a formula as a string.',
    kinds: 'r',
    refOnly: true,
    fn: ([r], ctx) => {
      const a = (r as RefValue).areas[0]
      return perCell(a, (row, col) => {
        const f = ctx.host.getFormula(a.sheetId, row, col)
        return f === undefined || ctx.host.formulaHidden(a.sheetId, row, col) ? ERR.NA : localFormula('=' + f, userRegion())
      })
    }
  },
  {
    name: 'HYPERLINK',
    sig: 'HYPERLINK(link_location, [friendly_name])',
    desc: 'Creates a shortcut or jump that opens a document stored on your hard drive, a network server, or on the Internet.',
    fn: ([l, n]) => (n === undefined ? str(l) : n)
  },
  {
    name: 'GETPIVOTDATA',
    sig: 'GETPIVOTDATA(data_field, pivot_table, [field1, item1], ...)',
    desc: 'Extracts data stored in a PivotTable.',
    kinds: 'a',
    // Reads the pivot's source directly, so it recalculates on every change.
    volatile: true,
    fn: (args, ctx) => {
      const [field, table, ...pairs] = args
      if (!(table instanceof RefValue)) throw isErr(table) ? table : ERR.REF
      const a = table.areas[0]
      const wb = ctx.host.workbook
      const pivot = pivotAt(wb, a.sheetId, a.r1, a.c1)
      if (!pivot) throw ERR.REF
      const name = ctx.scalar(field)
      if (isErr(name)) throw name
      if (pairs.length % 2) throw ERR.REF
      const items: [string, ReturnType<Ctx['scalar']>][] = []
      for (let i = 0; i < pairs.length; i += 2) {
        const f = ctx.scalar(pairs[i])
        const v = ctx.scalar(pairs[i + 1])
        if (isErr(f)) throw f
        if (isErr(v)) throw v
        items.push([String(f), v])
      }
      // Resolved against the last refreshed report (filters, hidden items, Show Values As).
      const hit = pivotLookup(pivot, String(name ?? ''), items)
      if (!hit) throw ERR.REF
      return ctx.host.readCell(a.sheetId, pivot.location.row + hit[0], pivot.location.col + hit[1])
    }
  }
])

void int
