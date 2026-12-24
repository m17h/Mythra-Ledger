/**
 * Streaming worksheet scanner (no DOM, no SAX): feed decoded XML text in chunks, get typed column
 * "slabs" of cells plus row attributes. indexOf-based; handles namespace prefixes (x:c), cells and
 * rows without `r`, inline/rich strings (phonetic runs skipped), t="d" ISO dates, errors, booleans,
 * array / dynamic-array formulas and shared formulas (expanded with the formula tokenizer).
 *
 * The text outside <sheetData> (head + tail: columns, views, merges, CF, validation, hyperlinks …)
 * is kept so the non-cell parts can be read by the regular importer.
 */
import { fromFileFormula } from '../../engine/fileformat'
import { translateFormulaText } from '../../engine/adjust'
import { tableFromFile, type FileTable } from '../../model/dataTable'
import { decodeText, findClose, hasRuns, runText, tagAttributes } from './xmlText'
import { decodeXString } from '../strings'

export const K_NULL = 0, K_NUM = 1, K_SST = 2, K_STR = 3, K_BOOL = 4, K_ERR = 5, K_DATE = 6
export const F_FORMULA = 1, F_ARRAY = 2, F_CM = 4, F_STR_RESULT = 8

/** A batch of cells in row-major order (one sheet). Typed arrays are transferable. */
export interface Slab {
  sheet: number
  n: number
  rows: Int32Array
  cols: Int32Array
  kind: Uint8Array
  /** Number, shared-string index, or boolean (0/1). */
  num: Float64Array
  /** cellXfs index from `s`, or -1 when absent. */
  xf: Int32Array
  /** Index into `strings` of the text value (K_STR/K_ERR/K_DATE), or -1. */
  str: Int32Array
  /** Index into `strings` of the model formula text (no "=", prefixes removed), or -1. */
  fml: Int32Array
  /** Index into `strings` of the formula's `ref` (array / dynamic array), or -1. */
  aux: Int32Array
  flags: Uint8Array
  strings: string[]
  /** Inline strings with formatting inside the text: [cell index, content of <is>]. */
  rich?: [number, string][]
}

/** Row attributes (only rows that have any), 0-based rows. */
export interface RowAttrs {
  rows: Int32Array
  xf: Int32Array
  ht: Float64Array
  /** 1 = hidden, 2 = collapsed, 4 = height of its own; sheets that hide every other row list them all */
  flags: Uint8Array
  outline: Uint8Array
}

export interface ScanCounters { cells: number; rows: number; formulas: number; shared: number; uncached: number }

const CAP = 16384

class SlabBuilder {
  n = 0
  rows = new Int32Array(CAP)
  cols = new Int32Array(CAP)
  kind = new Uint8Array(CAP)
  num = new Float64Array(CAP)
  xf = new Int32Array(CAP)
  str = new Int32Array(CAP)
  fml = new Int32Array(CAP)
  aux = new Int32Array(CAP)
  flags = new Uint8Array(CAP)
  strings: string[] = []
  rich: [number, string][] = []
  constructor(readonly sheet: number) {}
  get full() { return this.n === CAP }
  addString(s: string): number { this.strings.push(s); return this.strings.length - 1 }
  take(): Slab {
    const n = this.n
    const cut = <T extends { subarray(a: number, b: number): T; slice(a: number, b: number): T }>(a: T) => (n === CAP ? a : a.slice(0, n))
    const slab: Slab = { sheet: this.sheet, n, rows: cut(this.rows), cols: cut(this.cols), kind: cut(this.kind), num: cut(this.num), xf: cut(this.xf), str: cut(this.str), fml: cut(this.fml), aux: cut(this.aux), flags: cut(this.flags), strings: this.strings, ...(this.rich.length ? { rich: this.rich } : {}) }
    if (n === CAP) {
      this.rows = new Int32Array(CAP); this.cols = new Int32Array(CAP); this.kind = new Uint8Array(CAP); this.num = new Float64Array(CAP)
      this.xf = new Int32Array(CAP); this.str = new Int32Array(CAP); this.fml = new Int32Array(CAP); this.aux = new Int32Array(CAP); this.flags = new Uint8Array(CAP)
    }
    this.n = 0
    this.strings = []
    this.rich = []
    return slab
  }
}

/** Column letters -> 0-based index, or -1. */
function colIndex(s: string, from: number, to: number): number {
  let c = 0
  for (let i = from; i < to; i++) {
    const ch = s.charCodeAt(i) | 32
    if (ch < 97 || ch > 122) return -1
    c = c * 26 + (ch - 96)
  }
  return c - 1
}
/** Parse "AB12" (with optional $) into [row0, col0]; null when malformed. */
export function parseCellRef(ref: string): [number, number] | null {
  let i = 0
  if (ref[i] === '$') i++
  const a = i
  while (i < ref.length && /[A-Za-z]/.test(ref[i])) i++
  const col = colIndex(ref, a, i)
  if (ref[i] === '$') i++
  const row = Number(ref.slice(i))
  if (col < 0 || !Number.isInteger(row) || row < 1 || i === ref.length) return null
  return [row - 1, col]
}
function letters(col: number): string {
  let s = ''
  for (let n = col + 1; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s
  return s
}

/** Incremental FNV-1a over `parts.join('|')` (same as the importer's fingerprint()). */
class Fnv {
  h = 2166136261
  first = true
  add(s: string): void {
    if (!this.first) this.h = Math.imul(this.h ^ 124, 16777619) // '|'
    this.first = false
    for (let i = 0; i < s.length; i++) this.h = Math.imul(this.h ^ s.charCodeAt(i), 16777619)
  }
  get hex(): string { return (this.h >>> 0).toString(16) }
}

export interface ScannerOptions {
  sheet: number
  /** Emit a slab after this many rows for the very first batch (first screen), then every `blockRows`. */
  firstRows?: number
  blockRows?: number
  onSlab: (slab: Slab) => void
  /** Text of an ordinary cell formula -> model formula (io/fileFormulas.ts). Default: as it is. */
  formula?: (text: string) => string
}

type State = 'head' | 'data' | 'tail'
/** <sheetFormatPr zeroHeight="1">: rows are hidden unless the file lists them. */
export const ZERO_HEIGHT = /<(?:[\w.-]+:)?sheetFormatPr\b[^>]*\szeroHeight="(?:1|true)"/

export class SheetScanner {
  private state: State = 'head'
  private buf = ''
  private head = ''
  private tail = ''
  private slab: SlabBuilder
  private row = -1
  private col = -1
  private rowsInSlab = 0
  private firstDone = false
  private rowSig = new Fnv()
  /** Rows that are not listed are hidden. */
  private zero = false
  private rowList: { r: number; xf: number; ht: number; flags: number; outline: number }[] = []
  private shared = new Map<string, { formula: string; row: number; col: number }>()
  /** Addresses of cells with a `cm` attribute (dynamic arrays) and their formula refs. */
  readonly dynamic: { address: string; ref?: string }[] = []
  /** Cells with a `vm` attribute (pictures and other rich values). */
  readonly rich: { address: string; vm: number }[] = []
  /** Shared-formula masters (`<f t="shared" ref=…>`): anchor, ref range and model formula. */
  readonly sharedMasters: { row: number; col: number; ref: string; formula: string }[] = []
  /** Data tables (`<f t="dataTable">`): their cells come through as values. */
  readonly tables: FileTable[] = []
  readonly counters: ScanCounters = { cells: 0, rows: 0, formulas: 0, shared: 0, uncached: 0 }
  private firstRows: number
  private blockRows: number
  private plain: (text: string) => string

  constructor(private opts: ScannerOptions) {
    this.slab = new SlabBuilder(opts.sheet)
    this.firstRows = opts.firstRows ?? 64
    this.blockRows = opts.blockRows ?? 4096
    this.plain = opts.formula ?? fromFileFormula
  }

  push(text: string): void {
    if (this.state === 'tail') { this.tail += text; return }
    this.buf += text
    if (this.state === 'head') {
      const open = this.findOpen(this.buf, 'sheetData')
      if (open < 0) {
        // keep a small overlap in case "<sheetData" straddles chunks
        if (this.buf.length > 64) { this.head += this.buf.slice(0, -64); this.buf = this.buf.slice(-64) }
        return
      }
      const gt = this.buf.indexOf('>', open)
      if (gt < 0) return
      this.head += this.buf.slice(0, open)
      this.zero = ZERO_HEIGHT.test(this.head)
      if (this.buf.charCodeAt(gt - 1) === 47) { // <sheetData/>
        this.state = 'tail'
        this.tail = this.buf.slice(gt + 1)
        this.buf = ''
        return
      }
      this.buf = this.buf.slice(gt + 1)
      this.state = 'data'
    }
    this.parseData(false)
  }

  /** Finish: flush the last slab. Returns head/tail XML and row info. */
  end(): { head: string; tail: string; rowAttrs: RowAttrs; rowSignature: string } {
    if (this.state === 'data') this.parseData(true)
    if (this.state === 'head') this.head += this.buf
    this.buf = ''
    this.flush()
    const n = this.rowList.length
    const rowAttrs: RowAttrs = { rows: new Int32Array(n), xf: new Int32Array(n), ht: new Float64Array(n), flags: new Uint8Array(n), outline: new Uint8Array(n) }
    this.rowList.forEach((r, i) => { rowAttrs.rows[i] = r.r; rowAttrs.xf[i] = r.xf; rowAttrs.ht[i] = r.ht; rowAttrs.flags[i] = r.flags; rowAttrs.outline[i] = r.outline })
    return { head: this.head, tail: this.tail, rowAttrs, rowSignature: this.rowSig.hex }
  }

  private flush(): void {
    if (this.slab.n) this.opts.onSlab(this.slab.take())
    this.rowsInSlab = 0
  }

  /** `<local` or `<p:local` start tag (not a longer name). */
  private findOpen(s: string, local: string, from = 0): number {
    for (let i = s.indexOf(local, from); i >= 0; i = s.indexOf(local, i + 1)) {
      const after = s.charCodeAt(i + local.length)
      if (!(after === 62 || after === 47 || after <= 32 || Number.isNaN(after))) continue
      if (s.charCodeAt(i - 1) === 60) return i - 1
      if (s.charCodeAt(i - 1) === 58) {
        let j = i - 2
        while (j >= 0 && /[\w.-]/.test(s[j])) j--
        if (j >= 0 && s[j] === '<') return j
      }
    }
    return -1
  }

  private parseData(final: boolean): void {
    const s = this.buf
    let pos = 0
    const n = s.length
    while (pos < n) {
      const lt = s.indexOf('<', pos)
      if (lt < 0) { pos = n; break }
      // element local name
      let j = lt + 1
      const closing = s.charCodeAt(j) === 47
      if (closing) j++
      let nameStart = j
      while (j < n) {
        const ch = s.charCodeAt(j)
        if (ch <= 32 || ch === 62 || ch === 47) break
        if (ch === 58) nameStart = j + 1
        j++
      }
      if (j >= n) { pos = lt; break } // incomplete tag name
      const name = s.slice(nameStart, j)
      if (closing) {
        const gt = s.indexOf('>', j)
        if (gt < 0) { pos = lt; break }
        if (name === 'sheetData') {
          this.state = 'tail'
          this.tail = s.slice(gt + 1)
          this.buf = ''
          return
        }
        if (name === 'row') this.endRow()
        pos = gt + 1
        continue
      }
      const gt = s.indexOf('>', j)
      if (gt < 0) { pos = lt; break }
      if (name === 'c') {
        if (s.charCodeAt(gt - 1) === 47) {
          this.cell(s.slice(lt + 1, gt - 1), '')
          pos = gt + 1
          continue
        }
        const close = findClose(s, 'c', gt + 1)
        if (close < 0) { pos = lt; break }
        this.cell(s.slice(lt + 1, gt), s.slice(gt + 1, close))
        pos = s.indexOf('>', close) + 1
        continue
      }
      if (name === 'row') {
        this.startRow(s.slice(lt + 1, gt))
        if (s.charCodeAt(gt - 1) === 47) this.endRow()
        pos = gt + 1
        continue
      }
      pos = gt + 1 // anything else inside sheetData (extLst …) is ignored
    }
    this.buf = pos >= n ? '' : s.slice(pos)
    if (final && this.buf) this.buf = ''
  }

  private startRow(tag: string): void {
    const a = tagAttributes(tag)
    const r = a.r !== undefined ? parseInt(a.r, 10) - 1 : this.row + 1
    this.row = Number.isFinite(r) && r >= 0 ? r : this.row + 1
    this.col = -1
    this.counters.rows++
    if (a.outlineLevel !== undefined || a.collapsed !== undefined) this.rowSig.add(`${a.r ?? ''}:${a.outlineLevel ?? ''}:${a.collapsed ?? ''}`)
    const xf = a.s !== undefined ? parseInt(a.s, 10) : -1
    const ht = a.ht !== undefined ? parseFloat(a.ht) : NaN
    const hidden = a.hidden === '1' || a.hidden === 'true'
    const collapsed = a.collapsed === '1' || a.collapsed === 'true'
    const outline = a.outlineLevel !== undefined ? parseInt(a.outlineLevel, 10) || 0 : 0
    if (xf >= 0 || !Number.isNaN(ht) || hidden || collapsed || outline || this.zero) this.rowList.push({ r: this.row, xf, ht, flags: (hidden ? 1 : 0) | (collapsed ? 2 : 0) | (a.customHeight === '1' || a.customHeight === 'true' ? 4 : 0), outline })
  }

  private endRow(): void {
    this.rowsInSlab++
    const limit = this.firstDone ? this.blockRows : this.firstRows
    if (this.rowsInSlab >= limit) { this.firstDone = true; this.flush() }
  }

  private cell(tag: string, body: string): void {
    const a = tagAttributes(tag)
    let row = this.row, col = this.col + 1
    if (a.r !== undefined) {
      const rc = parseCellRef(a.r)
      if (rc) { row = rc[0]; col = rc[1] }
    }
    if (row < 0) row = 0
    this.col = col
    const b = this.slab
    if (b.full) this.flush()
    const i = b.n++
    b.rows[i] = row
    b.cols[i] = col
    b.xf[i] = a.s !== undefined ? parseInt(a.s, 10) : -1
    b.str[i] = -1
    b.fml[i] = -1
    b.aux[i] = -1
    let flags = 0
    const t = a.t
    if (a.cm !== undefined) flags |= F_CM
    if (a.vm !== undefined) this.rich.push({ address: letters(col) + (row + 1), vm: Number(a.vm) })
    this.counters.cells++
    // body: <f>, <v>, <is>
    let v: string | undefined
    let inline: string | undefined
    let runs: string | undefined
    let fText: string | undefined
    let fAttrs: Record<string, string> | undefined
    let p = 0
    while (p < body.length) {
      const lt = body.indexOf('<', p)
      if (lt < 0) break
      let j = lt + 1
      let ns = j
      while (j < body.length) {
        const ch = body.charCodeAt(j)
        if (ch <= 32 || ch === 62 || ch === 47) break
        if (ch === 58) ns = j + 1
        j++
      }
      const nm = body.slice(ns, j)
      const gt = body.indexOf('>', j)
      if (gt < 0) break
      const selfClose = body.charCodeAt(gt - 1) === 47
      if (nm === 'f' || nm === 'v' || nm === 'is') {
        const attrs = nm === 'f' ? tagAttributes(body.slice(lt + 1, selfClose ? gt - 1 : gt)) : undefined
        let text = ''
        let next = gt + 1
        if (!selfClose) {
          const close = findClose(body, nm, gt + 1)
          const end = close < 0 ? body.length : close
          text = body.slice(gt + 1, end)
          next = close < 0 ? body.length : body.indexOf('>', close) + 1
        }
        if (nm === 'f') { fAttrs = attrs; fText = text ? decodeText(text) : '' }
        else if (nm === 'v') v = text ? decodeText(text) : undefined
        else { inline = decodeXString(runText(text)); if (hasRuns(text)) runs = text }
        p = next
        continue
      }
      p = gt + 1
    }
    // Formula (ExcelJS: formula text or any `t` makes it a formula cell).
    let isFormula = false
    if (fAttrs) {
      const shareType = fAttrs.t
      if (shareType === 'dataTable') {
        const table = tableFromFile(fAttrs)
        if (table) this.tables.push({ ref: fAttrs.ref, formula: table })
      }
      const address = letters(col) + (row + 1)
      let formula: string | undefined = fText || undefined
      if (shareType === 'shared' && fAttrs.si !== undefined) {
        if (fAttrs.ref !== undefined) {
          formula = formula ? this.plain(formula) : undefined
          if (formula) {
            this.shared.set(fAttrs.si, { formula, row, col })
            this.sharedMasters.push({ row, col, ref: fAttrs.ref, formula })
          }
        } else {
          const master = this.shared.get(fAttrs.si)
          formula = master ? translateFormulaText(master.formula, { row: master.row, col: master.col }, { row, col }) : undefined
          if (master) this.counters.shared++
        }
      } else if (formula) formula = a.cm === undefined && shareType !== 'array' ? this.plain(formula) : fromFileFormula(formula)
      isFormula = !!(fText || shareType)
      if (formula) {
        b.fml[i] = b.addString(formula)
        flags |= F_FORMULA
        this.counters.formulas++
        if (shareType === 'array' && fAttrs.ref) { flags |= F_ARRAY; b.aux[i] = b.addString(fAttrs.ref) }
      }
      if (a.cm !== undefined) this.dynamic.push({ address, ref: fAttrs.ref })
    } else if (a.cm !== undefined) this.dynamic.push({ address: letters(col) + (row + 1) })
    if (t === 'str') flags |= F_STR_RESULT
    b.flags[i] = flags
    // Value
    let kind = K_NULL
    let num = 0
    if (isFormula) {
      if ((v === undefined || v === '') && t !== 'str') this.counters.uncached++
      if (v !== undefined && v !== '') {
        if (t === 'str') { kind = K_STR; b.str[i] = b.addString(decodeXString(v)) }
        else if (t === 'b') { kind = K_BOOL; num = parseInt(v, 10) !== 0 ? 1 : 0 }
        else if (t === 'e') { kind = K_ERR; b.str[i] = b.addString(v) }
        else { kind = K_NUM; num = parseFloat(v) }
      }
    } else if (t === 'inlineStr') {
      if (inline !== undefined) { kind = K_STR; b.str[i] = b.addString(inline); if (runs) b.rich.push([i, runs]) }
    } else if (v !== undefined && v !== '') {
      switch (t) {
        case 's': kind = K_SST; num = parseInt(v, 10); break
        case 'str': kind = K_STR; b.str[i] = b.addString(decodeXString(v)); break
        case 'b': kind = K_BOOL; num = parseInt(v, 10) !== 0 ? 1 : 0; break
        case 'e': kind = K_ERR; b.str[i] = b.addString(v); break
        case 'd': kind = K_DATE; b.str[i] = b.addString(v); break
        default: kind = K_NUM; num = parseFloat(v)
      }
    }
    b.kind[i] = kind
    b.num[i] = num
  }
}
