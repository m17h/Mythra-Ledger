/**
 * Encoded cell blocks for the background save.
 *
 * The renderer encodes a sheet's cells in 4096-row blocks into typed arrays + one UTF-8 string
 * buffer (no Cell objects cross a thread/process boundary, nothing to structured-clone but
 * ArrayBuffers). The io-host turns each block into SpreadsheetML `<row>` XML — byte-for-byte the
 * output of sheetWriter.writeSheetData — and caches it per block key, so an unchanged block is
 * never re-encoded, re-serialised or re-compressed.
 * Pure TS (renderer, io-host, tests).
 */
import { MAX_COLS, colToLetters, formatRange } from '../../model/address'
import type { Cell } from '../../model/types'
import { errorFromText, errorText, isError, shownError } from '../../model/types'
import { escapeXml } from '../ooxml'
import { fileError } from '../fileErrors'
import { encodeXString } from '../strings'
import { tableToFile } from '../../model/dataTable'
import type { LongStringCell } from '../longStrings'
import type { NativeRow } from '../sheetWriter'
import type { FileFormula } from '../fileFormulas'

export const BLOCK_ROWS = 4096
export const blockOf = (row: number) => Math.floor(row / BLOCK_ROWS)

export const V_NULL = 0, V_NUM = 1, V_STR = 2, V_BOOL = 3, V_ERR = 4, V_NONFINITE = 5
/** B_DYNAMIC: the formula has to be a dynamic array in files (io/fileFormulas.ts). */
export const B_FORMULA = 1, B_ARRAY = 2, B_DYNAMIC = 4
/** Model formula of a cell -> what files say for it. */
export type WriteFormula = (formula: string) => FileFormula
const AS_IS: WriteFormula = text => ({ text, dynamic: false })
/** Whether a block has formulas that are dynamic arrays. */
export const hasDynamicFormula = (b: EncodedBlock): boolean => b.flags.some(f => (f & B_DYNAMIC) !== 0)

export interface EncodedBlock {
  /** Stable identity of this exact content (changes whenever the block is re-encoded). */
  key: string
  block: number
  n: number
  rows: Int32Array
  cols: Int32Array
  vkind: Uint8Array
  num: Float64Array
  /** Model style id (cell, else row, else column style at encode time); 0 = default. */
  style: Int32Array
  flags: Uint8Array
  /** String table: UTF-8 bytes of all strings concatenated + UTF-16 offsets into the decoded text. */
  text: Uint8Array
  /** Rare ill-formed JS strings use JSON transport so UTF-8 never replaces lone surrogates. */
  jsonText?: true
  offs: Int32Array
  /** String index of the value (V_STR / V_ERR), formula, array range (A1) — or -1. */
  str: Int32Array
  fml: Int32Array
  arr: Int32Array
}

/** Buffers of an encoded block (for postMessage transfer lists). */
export const blockBuffers = (b: EncodedBlock): ArrayBuffer[] => [b.rows, b.cols, b.vkind, b.num, b.style, b.flags, b.text, b.offs, b.str, b.fml, b.arr].map(a => a.buffer as ArrayBuffer)

/**
 * Encode cells (already sorted row-major, all inside `block`). `styleAt` resolves the effective
 * style like the classic writer: the cell's own, else row style, else column style.
 */
export function encodeBlock(key: string, block: number, keys: ArrayLike<number>, cells: ArrayLike<Cell>, styleAt: (row: number, col: number, cell: Cell) => number, write: WriteFormula = AS_IS): EncodedBlock {
  const n = keys.length
  const rows = new Int32Array(n), cols = new Int32Array(n), vkind = new Uint8Array(n), num = new Float64Array(n)
  const style = new Int32Array(n), flags = new Uint8Array(n), str = new Int32Array(n).fill(-1), fml = new Int32Array(n).fill(-1), arr = new Int32Array(n).fill(-1)
  const strings: string[] = []
  const add = (s: string) => { strings.push(s); return strings.length - 1 }
  for (let i = 0; i < n; i++) {
    const k = keys[i], c = cells[i]
    const r = Math.floor(k / MAX_COLS), col = k - r * MAX_COLS
    rows[i] = r
    cols[i] = col
    style[i] = styleAt(r, col, c)
    const v = c.value
    if (v === null || v === undefined) vkind[i] = V_NULL
    else if (typeof v === 'number') { if (Number.isFinite(v)) { vkind[i] = V_NUM; num[i] = v } else vkind[i] = V_NONFINITE }
    else if (typeof v === 'boolean') { vkind[i] = V_BOOL; num[i] = v ? 1 : 0 }
    else if (isError(v)) { vkind[i] = V_ERR; str[i] = add(errorText(v)) }
    else { vkind[i] = V_STR; str[i] = add(String(v)) }
    let f = 0
    if (c.formula !== undefined) {
      f |= B_FORMULA
      if (c.arrayRange) fml[i] = add(c.formula)
      else { const w = write(c.formula); fml[i] = add(w.text); if (w.dynamic) f |= B_DYNAMIC }
    }
    if (c.arrayRange) { f |= B_ARRAY; arr[i] = add(formatRange(c.arrayRange)) }
    flags[i] = f
  }
  // One UTF-8 buffer for all strings; offsets are UTF-16 offsets into the decoded text (lone
  // surrogates are made well-formed first so encoding keeps every string's length).
  return { key, block, n, rows, cols, vkind, num, style, flags, ...packStrings(strings), str, fml, arr }
}

/** Minimal shape of the Storage agent's BlockSnapshot (model/sheet.ts) that the encoder reads. */
export interface StoreBlockSnapshot {
  keys: Int32Array
  tags: Uint8Array
  nums: Float64Array
  strings: string[]
  styles: Uint32Array
  formulas: (string | undefined)[]
  flags: Uint8Array
  arrays: Map<number, import('../../model/address').RangeAddress>
}
const SNAP_NUM = 2, SNAP_STR = 3, SNAP_TRUE = 4, SNAP_FALSE = 5, SNAP_ERR = 7

/**
 * Encode straight from the columnar store's typed block snapshot (no Cell objects). Same output
 * as encodeBlock over the same cells.
 */
export function encodeSnapshot(key: string, block: number, snap: StoreBlockSnapshot, styleAt: (row: number, col: number, own: number) => number, write: WriteFormula = AS_IS): EncodedBlock {
  const n = snap.keys.length
  const base = block * BLOCK_ROWS
  const rows = new Int32Array(n), cols = new Int32Array(n), vkind = new Uint8Array(n), num = new Float64Array(n)
  const style = new Int32Array(n), flags = new Uint8Array(n), str = new Int32Array(n).fill(-1), fml = new Int32Array(n).fill(-1), arr = new Int32Array(n).fill(-1)
  const strings: string[] = []
  const add = (s: string) => { strings.push(s); return strings.length - 1 }
  for (let i = 0; i < n; i++) {
    const k = snap.keys[i]
    const dr = Math.floor(k / MAX_COLS), col = k - dr * MAX_COLS, row = base + dr
    rows[i] = row
    cols[i] = col
    style[i] = styleAt(row, col, snap.styles[i])
    const t = snap.tags[i], v = snap.nums[i]
    if (t === SNAP_NUM) { if (Number.isFinite(v)) { vkind[i] = V_NUM; num[i] = v } else vkind[i] = V_NONFINITE }
    else if (t === SNAP_STR) { vkind[i] = V_STR; str[i] = add(snap.strings[v]) }
    else if (t === SNAP_TRUE || t === SNAP_FALSE) { vkind[i] = V_BOOL; num[i] = t === SNAP_TRUE ? 1 : 0 }
    else if (t === SNAP_ERR) { vkind[i] = V_ERR; str[i] = add(snap.strings[v]) }
    else vkind[i] = V_NULL
    let f = 0
    const formula = snap.formulas[i], range = snap.arrays.get(i)
    if (formula !== undefined) {
      f |= B_FORMULA
      if (range) fml[i] = add(formula)
      else { const w = write(formula); fml[i] = add(w.text); if (w.dynamic) f |= B_DYNAMIC }
    }
    if (range) { f |= B_ARRAY; arr[i] = add(formatRange(range)) }
    flags[i] = f
  }
  return { key, block, n, rows, cols, vkind, num, style, flags, ...packStrings(strings), str, fml, arr }
}

function packStrings(strings: string[]): Pick<EncodedBlock, 'text' | 'offs' | 'jsonText'> {
  const jsonText = strings.some(s => !(s as string & { isWellFormed(): boolean }).isWellFormed())
  const packed = jsonText ? strings.map(s => JSON.stringify(s)) : strings
  const offs = new Int32Array(packed.length + 1)
  for (let i = 0, at = 0; i < packed.length; i++) { offs[i] = at; at += packed[i].length; offs[i + 1] = at }
  return { text: new TextEncoder().encode(packed.join('')), offs, ...(jsonText ? { jsonText: true as const } : {}) }
}

/** Decode the string table of a block. */
export function blockStrings(b: EncodedBlock): string[] {
  const count = b.offs.length - 1
  if (count <= 0) return []
  const all = new TextDecoder().decode(b.text)
  const out: string[] = new Array(count)
  for (let i = 0; i < count; i++) { const s = all.slice(b.offs[i], b.offs[i + 1]); out[i] = b.jsonText ? JSON.parse(s) : s }
  return out
}

// XML 1.0 forbids most C0 controls even when escaped (same as sheetWriter).
const INVALID_XML = /[\u0000-\u0008\u000B\u000C\u000E-\u001F￾￿]/g
const text = (s: string) => escapeXml(s.replace(INVALID_XML, ''))

export interface BlockXmlContext {
  /** Style id -> cellXfs index. */
  xf: (styleId: number) => number
  /** Row attributes written by the skeleton (1-based row -> attrs), all rows of the sheet. */
  nativeRows: Map<number, NativeRow>
  formulaToFile: (formula: string) => string
  /** Cells whose results spill (A1) -> spill ref. Other dynamic arrays have B_DYNAMIC only. */
  dynamic: Set<string>
  dynamicRanges: Record<string, string>
  /** Content of <is> for a text with formatting inside it. */
  rich?: (styleId: number, text: string) => string | undefined
  /** Pictures in cells: the value (errorText) -> `vm`. */
  pictures?: ReadonlyMap<string, number>
}

export interface BlockXml {
  xml: string
  /** Bounds of written cells (0-based) or -1 when none. */
  minR: number; maxR: number; minC: number; maxC: number
  hasDynamic: boolean
  longStringCount?: number
  longStrings?: LongStringCell[]
}

/**
 * `<row>` XML for one block: the rows with cells in it plus skeleton rows (height/style/outline
 * only) inside the block's row range. Concatenating every block's XML in order gives exactly
 * writeSheetData's <sheetData> content.
 */
export function blockXml(b: EncodedBlock, strings: string[], nativeRowList: number[], ctx: BlockXmlContext): BlockXml {
  let buf = ''
  let minR = -1, maxR = -1, minC = Infinity, maxC = -1
  let hasDynamic = false
  let longStringCount = 0
  const longStrings: LongStringCell[] = []
  let ni = 0
  let inner: string | undefined
  const open = (r1: number) => { buf += `<row r="${r1}"${ctx.nativeRows.get(r1)?.attrs ?? ''}>` }
  let j = 0
  const n = b.n
  while (j < n || ni < nativeRowList.length) {
    const nextCellRow = j < n ? b.rows[j] + 1 : Infinity
    if (ni < nativeRowList.length && nativeRowList[ni] < nextCellRow) {
      open(nativeRowList[ni])
      buf += '</row>'
      ni++
      continue
    }
    if (ni < nativeRowList.length && nativeRowList[ni] === nextCellRow) ni++
    const row = nextCellRow - 1
    open(nextCellRow)
    if (minR < 0) minR = row
    maxR = row
    for (; j < n && b.rows[j] === row; j++) {
      const col = b.cols[j]
      if (col < minC) minC = col
      if (col > maxC) maxC = col
      const ref = colToLetters(col) + nextCellRow
      const sid = b.style[j]
      const xf = sid ? ctx.xf(sid) : 0
      const s = xf ? ` s="${xf}"` : ''
      let vk = b.vkind[j]
      const err = vk === V_ERR ? strings[b.str[j]] : '', pic = ctx.pictures?.get(err), vm = pic === undefined ? '' : ` vm="${pic}"`
      // A data type of another file is only its text here.
      const lost = vk === V_ERR && pic === undefined && err.includes('\u0001') ? errorFromText(err) : undefined
      if (lost?.data) vk = V_STR
      const isStr = vk === V_STR
      const vText = vk === V_NUM ? String(b.num[j]) : vk === V_BOOL ? (b.num[j] ? '1' : '0') : vk === V_ERR ? fileError(errorFromText(err).code, (b.flags[j] & B_FORMULA) !== 0) : vk === V_NONFINITE ? '#NUM!' : isStr ? (lost ? shownError(lost) : strings[b.str[j]]) : null
      if (isStr && vText!.length > 32767) { longStringCount++; if (longStrings.length < 20) longStrings.push({ address: ref, length: vText!.length }) }
      if (b.flags[j] & B_FORMULA) {
        const t = vText === null ? '' : isStr ? 'str' : vk === V_BOOL ? 'b' : vk === V_ERR || vk === V_NONFINITE ? 'e' : ''
        const isArray = (b.flags[j] & B_ARRAY) !== 0
        const table = isArray ? tableToFile(strings[b.fml[j]], strings[b.arr[j]], ref) : undefined
        if (table !== undefined) {
          buf += `<c r="${ref}"${s}${t ? ` t="${t}"` : ''}>${table}${vText === null ? '' : `<v>${t === 'str' ? escapeXml(encodeXString(vText)) : vText}</v>`}</c>`
          continue
        }
        const dyn = !isArray && ((b.flags[j] & B_DYNAMIC) !== 0 || ctx.dynamic.has(ref))
        if (dyn) hasDynamic = true
        const f = text(ctx.formulaToFile(strings[b.fml[j]]))
        const fTag = isArray ? `<f t="array" ref="${strings[b.arr[j]]}">` : dyn ? `<f t="array" ref="${escapeXml(ctx.dynamicRanges[ref] ?? ref)}">` : '<f>'
        buf += `<c r="${ref}"${s}${t ? ` t="${t}"` : ''}${dyn ? ' cm="1"' : ''}${vm}>${fTag}${f}</f>${vText === null ? '' : `<v>${t === 'str' ? escapeXml(encodeXString(vText)) : vText}</v>`}</c>`
      } else if (vText === null) buf += `<c r="${ref}"${s}/>`
      else if (isStr && ctx.rich && (inner = ctx.rich(sid, vText)) !== undefined) buf += `<c r="${ref}"${s} t="inlineStr"><is>${inner}</is></c>`
      else if (isStr) buf += `<c r="${ref}"${s} t="inlineStr"><is><t${/^\s|\s$/.test(vText) ? ' xml:space="preserve"' : ''}>${escapeXml(encodeXString(vText))}</t></is></c>`
      else {
        const t = vk === V_BOOL ? 'b' : vk === V_ERR || vk === V_NONFINITE ? 'e' : ''
        buf += `<c r="${ref}"${s}${t ? ` t="${t}"` : ''}${vm}><v>${vText}</v></c>`
      }
    }
    buf += '</row>'
  }
  return { xml: buf, minR, maxR, minC: maxC < 0 ? -1 : minC, maxC, hasDynamic, ...(longStringCount ? { longStringCount, longStrings } : {}) }
}

/** Native (skeleton) row numbers (1-based) falling inside a block, sorted. */
export function nativeRowsInBlock(sortedNative: number[], block: number): number[] {
  const lo = block * BLOCK_ROWS + 1, hi = lo + BLOCK_ROWS
  let a = 0, b = sortedNative.length
  while (a < b) { const m = (a + b) >> 1; if (sortedNative[m] < lo) a = m + 1; else b = m }
  const out: number[] = []
  for (let i = a; i < sortedNative.length && sortedNative[i] < hi; i++) out.push(sortedNative[i])
  return out
}
