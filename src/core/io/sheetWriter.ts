/**
 * Streaming <sheetData> writer for large worksheets.
 *
 * ExcelJS keeps a full object model of every cell (~1 KB each with styles), so a 200k×20 sheet
 * ran out of memory on save. For big sheets the exporter gives ExcelJS no cells at all — it still
 * writes everything else (styles, row/column settings, merges, CF, tables, drawings, notes) — and
 * this module writes the cell data directly as UTF-8 chunks.
 *
 * Consistency: `snapshotCells` captures the sheet's Cell objects synchronously. Cell user data is
 * immutable (Workbook.setCell always stores a NEW Cell object), so edits made while the export is
 * yielding never leak into the file: it is exactly the document at the moment the save started.
 *
 * Cooperative: the writer yields to the event loop every ~12 ms of work, so typing, scrolling and
 * painting continue during a big Save or AutoRecover.
 * Pure TS (no DOM, no Node).
 */
import { MAX_COLS, colToLetters, formatAddress, formatRange, parseRange } from '../model/address'
import type { Sheet } from '../model/sheet'
import { tableToFile } from '../model/dataTable'
import type { Cell, CellValue } from '../model/types'
import { isError } from '../model/types'
import { fileError } from './fileErrors'
import { escapeXml } from './ooxml'
import { encodeXString } from './strings'

/** Sheets with more stored cells than this use the streaming writer. */
export const LARGE_SHEET_CELLS = 50_000
/** Mutable for tests (force the streaming path on small sheets). */
export const exportLimits = { largeSheetCells: LARGE_SHEET_CELLS }

export interface CellSnapshot {
  /** Cell keys (row * MAX_COLS + col) in row-major order. */
  keys: Float64Array
  cells: Cell[]
  /** Row / column default styles at snapshot time (cells without their own style use them). */
  rowStyles: Map<number, number>
  colStyles: Map<number, number>
}

/**
 * Synchronous, consistent capture of a sheet's cells, sorted row-major. This is the only part of a
 * large save that cannot yield, so it does the minimum: one pass over the map, and a counting sort
 * by row only when the map is not already in row-major order (imports and fills usually are).
 */
export function snapshotCells(sheet: Sheet): CellSnapshot {
  const n = sheet.cells.size
  let keys = new Float64Array(n)
  let cells: Cell[] = new Array(n)
  let i = 0
  let sorted = true
  let prev = -1
  for (const [k, c] of sheet.cells) {
    keys[i] = k
    cells[i++] = c
    if (k < prev) sorted = false
    prev = k
  }
  if (!sorted) {
    let maxRow = 0
    for (let j = 0; j < n; j++) {
      const r = Math.floor(keys[j] / MAX_COLS)
      if (r > maxRow) maxRow = r
    }
    const counts = new Int32Array(maxRow + 2)
    for (let j = 0; j < n; j++) counts[Math.floor(keys[j] / MAX_COLS) + 1]++
    for (let r = 1; r < counts.length; r++) counts[r] += counts[r - 1]
    const k2 = new Float64Array(n)
    const c2: Cell[] = new Array(n)
    for (let j = 0; j < n; j++) {
      const pos = counts[Math.floor(keys[j] / MAX_COLS)]++
      k2[pos] = keys[j]
      c2[pos] = cells[j]
    }
    keys = k2
    cells = c2
    // Within a row: insertion sort by column (rows are short and usually already ordered).
    for (let a = 0; a < n; ) {
      const row = Math.floor(keys[a] / MAX_COLS)
      let b = a + 1
      while (b < n && Math.floor(keys[b] / MAX_COLS) === row) b++
      for (let x = a + 1; x < b; x++) {
        const k = keys[x]
        const c = cells[x]
        let y = x - 1
        while (y >= a && keys[y] > k) {
          keys[y + 1] = keys[y]
          cells[y + 1] = cells[y]
          y--
        }
        keys[y + 1] = k
        cells[y + 1] = c
      }
      a = b
    }
  }
  return { keys, cells, rowStyles: new Map(sheet.rowStyles), colStyles: new Map(sheet.colStyles) }
}

/** Yield to the event loop (macrotask) so input and painting can run. */
export function yieldToEventLoop(): Promise<void> {
  // Structural type: the DOM and Node MessageChannel typings differ; both support this.
  type Port = { onmessage: ((e: unknown) => void) | null; close(): void; postMessage(v: unknown): void }
  const g = globalThis as unknown as { MessageChannel?: new () => { port1: Port; port2: Port } }
  if (g.MessageChannel) {
    return new Promise((resolve) => {
      const ch = new g.MessageChannel!()
      ch.port1.onmessage = () => {
        ch.port1.close()
        resolve()
      }
      ch.port2.postMessage(0)
    })
  }
  return new Promise((resolve) => setTimeout(resolve, 0))
}

/** Calls `yieldToEventLoop` whenever ~`budgetMs` of synchronous work has passed. */
export class Cooperative {
  private last = performance.now()
  /** Number of times we yielded (for tests / perf reporting). */
  yields = 0
  constructor(private budgetMs = 12) {}
  /** True when the budget is used up (then await yieldNow()). Cheap: no promise per check. */
  due(): boolean {
    return performance.now() - this.last >= this.budgetMs
  }
  async maybeYield(): Promise<void> {
    if (this.due()) await this.yieldNow()
  }
  async yieldNow(): Promise<void> {
    this.yields++
    await yieldToEventLoop()
    this.last = performance.now()
  }
}

// XML 1.0 forbids most C0 controls even when escaped.
const INVALID_XML = /[\u0000-\u0008\u000B\u000C\u000E-\u001F￾￿]/g
const text = (s: string) => escapeXml(s.replace(INVALID_XML, ''))

const DYNAMIC_FN = /(?:^|[^A-Z0-9_.])(?:_xlfn\.)?(?:_xlws\.)?(SEQUENCE|FILTER|UNIQUE|SORT|SORTBY|RANDARRAY|TAKE|DROP|TOCOL|TOROW|HSTACK|VSTACK|CHOOSECOLS|CHOOSEROWS|WRAPCOLS|WRAPROWS|EXPAND)\s*\(/i

export interface NativeRow {
  /** Attribute text of ExcelJS's <row> (height, hidden, outline, style), without r/spans. */
  attrs: string
  outlineLevel?: string
  collapsed?: string
}

export interface SheetDataOptions {
  /** Style id -> cellXfs index (from the style probe). */
  xf: (styleId: number) => number
  /** Row settings ExcelJS wrote (rows with heights, styles, outline …), by 1-based row number. */
  nativeRows: Map<number, NativeRow>
  /** Model formula -> file formula (prefixes _xlfn. etc.). */
  formulaToFile: (formula: string) => string
  /** Addresses that were dynamic-array formulas in the source file (cm attribute). */
  dynamic?: Iterable<string>
  dynamicRanges?: Record<string, string>
  co?: Cooperative
}

export interface SheetDataResult {
  /** UTF-8 chunks of `<sheetData>…</sheetData>`. */
  parts: Uint8Array[]
  bytes: number
  /** `${r}:${outlineLevel}:${collapsed}` per written row (matches the import-side signature). */
  rowSignature: string[]
  hasDynamic: boolean
  /** Used range of the written cells (for <dimension>). */
  dimension: string
}

function valueXml(v: CellValue, formulaResult: boolean): { t: string; v: string | null } {
  if (v === null || v === undefined) return { t: '', v: null }
  if (typeof v === 'number') return Number.isFinite(v) ? { t: '', v: String(v) } : { t: 'e', v: '#NUM!' }
  if (typeof v === 'boolean') return { t: 'b', v: v ? '1' : '0' }
  if (isError(v)) { const code = fileError(v.code, formulaResult); return { t: code ? 'e' : '', v: code } }
  return { t: formulaResult ? 'str' : 'inlineStr', v }
}

/** Write a sheet's cells (from a snapshot) as SpreadsheetML <sheetData>, cooperatively. */
export async function writeSheetData(snap: CellSnapshot, opts: SheetDataOptions): Promise<SheetDataResult> {
  const co = opts.co ?? new Cooperative()
  const enc = new TextEncoder()
  const parts: Uint8Array[] = []
  let bytes = 0
  let buf = ''
  const flush = () => {
    if (!buf) return
    const u = enc.encode(buf)
    parts.push(u)
    bytes += u.length
    buf = ''
  }
  // Pass 1: dynamic arrays (anchors and their spill extents).
  const dynamic = new Set<string>(opts.dynamic ?? [])
  const ranges: Record<string, string> = { ...(opts.dynamicRanges ?? {}) }
  const n = snap.keys.length
  for (let j = 0; j < n; j++) {
    const c = snap.cells[j]
    if (c.formula && !c.arrayRange && DYNAMIC_FN.test(c.formula)) {
      const r = Math.floor(snap.keys[j] / MAX_COLS)
      dynamic.add(formatAddress({ row: r, col: snap.keys[j] - r * MAX_COLS }))
    }
    if (c.spillParent) {
      const r = Math.floor(snap.keys[j] / MAX_COLS)
      const col = snap.keys[j] - r * MAX_COLS
      const parent = formatAddress(c.spillParent)
      const prior = ranges[parent] ? parseRange(ranges[parent]) : null
      dynamic.add(parent)
      ranges[parent] = formatRange({ start: c.spillParent, end: { row: Math.max(r, prior?.end.row ?? r), col: Math.max(col, prior?.end.col ?? col) } })
    }
    if ((j & 4095) === 0 && co.due()) await co.yieldNow()
  }
  let hasDynamic = false
  const rowSignature: string[] = []
  const native = [...opts.nativeRows.keys()].sort((a, b) => a - b)
  let ni = 0
  let minR = Infinity
  let maxR = -1
  let minC = Infinity
  let maxC = -1
  const openRow = (r1: number) => {
    const nr = opts.nativeRows.get(r1)
    if (nr?.outlineLevel !== undefined || nr?.collapsed !== undefined) rowSignature.push(`${r1}:${nr?.outlineLevel ?? ''}:${nr?.collapsed ?? ''}`)
    buf += `<row r="${r1}"${nr?.attrs ?? ''}>`
  }
  buf += '<sheetData>'
  let j = 0
  while (j < n || ni < native.length) {
    const nextCellRow = j < n ? Math.floor(snap.keys[j] / MAX_COLS) + 1 : Infinity
    // Rows ExcelJS wrote that have no cells (height / style / hidden / outline only).
    if (ni < native.length && native[ni] < nextCellRow) {
      openRow(native[ni])
      buf += '</row>'
      ni++
      continue
    }
    if (ni < native.length && native[ni] === nextCellRow) ni++
    const row = nextCellRow - 1
    openRow(nextCellRow)
    if (row < minR) minR = row
    if (row > maxR) maxR = row
    for (; j < n && Math.floor(snap.keys[j] / MAX_COLS) === row; j++) {
      const col = snap.keys[j] - row * MAX_COLS
      if (col < minC) minC = col
      if (col > maxC) maxC = col
      const c = snap.cells[j]
      const ref = colToLetters(col) + nextCellRow
      let sid = c.styleId
      if (!sid && (snap.rowStyles.size || snap.colStyles.size)) sid = snap.rowStyles.get(row) ?? snap.colStyles.get(col)
      const xf = sid ? opts.xf(sid) : 0
      const s = xf ? ` s="${xf}"` : ''
      if (c.formula !== undefined) {
        const { t, v } = valueXml(c.value, true)
        const table = c.arrayRange && tableToFile(c.formula, formatRange(c.arrayRange), ref)
        if (table !== undefined) {
          buf += `<c r="${ref}"${s}${t ? ` t="${t}"` : ''}>${table}${v === null ? '' : `<v>${t === 'str' ? escapeXml(encodeXString(v)) : v}</v>`}</c>`
          continue
        }
        const dyn = !c.arrayRange && dynamic.has(ref)
        if (dyn) hasDynamic = true
        const f = text(opts.formulaToFile(c.formula))
        const fTag = c.arrayRange ? `<f t="array" ref="${formatRange(c.arrayRange)}">` : dyn ? `<f t="array" ref="${escapeXml(ranges[ref] ?? ref)}" aca="1">` : '<f>'
        buf += `<c r="${ref}"${s}${t ? ` t="${t}"` : ''}${dyn ? ' cm="1"' : ''}>${fTag}${f}</f>${v === null ? '' : `<v>${t === 'str' ? escapeXml(encodeXString(v)) : v}</v>`}</c>`
      } else {
        const { t, v } = valueXml(c.value, false)
        if (v === null) buf += `<c r="${ref}"${s}/>`
        else if (t === 'inlineStr') buf += `<c r="${ref}"${s} t="inlineStr"><is><t${/^\s|\s$/.test(v) ? ' xml:space="preserve"' : ''}>${escapeXml(encodeXString(v))}</t></is></c>`
        else buf += `<c r="${ref}"${s}${t ? ` t="${t}"` : ''}><v>${v}</v></c>`
      }
    }
    buf += '</row>'
    if (buf.length > 1 << 20) flush()
    if (co.due()) await co.yieldNow()
  }
  buf += '</sheetData>'
  flush()
  const dimension = maxR < 0 ? 'A1' : formatRange({ start: { row: minR, col: minC }, end: { row: maxR, col: maxC } })
  return { parts, bytes, rowSignature, hasDynamic, dimension }
}

/** Row attributes ExcelJS wrote in a (cell-less) sheetData, by 1-based row number. */
export function nativeRowsFrom(sheetDataXml: string): Map<number, NativeRow> {
  const out = new Map<number, NativeRow>()
  for (const m of sheetDataXml.matchAll(/<row\b([^>]*?)\/?>/g)) {
    const attrs = m[1]
    const r = /\br="(\d+)"/.exec(attrs)
    if (!r) continue
    const rest = attrs.replace(/\s+r="\d+"/, '').replace(/\s+spans="[^"]*"/, '')
    out.set(Number(r[1]), { attrs: rest, outlineLevel: /\boutlineLevel="([^"]*)"/.exec(attrs)?.[1], collapsed: /\bcollapsed="([^"]*)"/.exec(attrs)?.[1] })
  }
  return out
}

/** `${r}:${outlineLevel}:${collapsed}` of the rows carrying outline attributes (sidecar signature). */
export function outlineRowSignature(nativeRows: Map<number, NativeRow>): string[] {
  return [...nativeRows].sort((a, b) => a[0] - b[0]).filter(([, nr]) => nr.outlineLevel !== undefined || nr.collapsed !== undefined).map(([r, nr]) => `${r}:${nr.outlineLevel ?? ''}:${nr.collapsed ?? ''}`)
}

/**
 * Add empty `<c r="…"/>` elements (0-based [row, col]) to a worksheet's <sheetData>, in order.
 * ExcelJS never writes a cell with no value and no style id, but an empty cell at the default style
 * inside a formatted row/column must exist: it overrides the line style.
 */
export function injectEmptyCells(xml: string, cells: [number, number][]): string {
  if (!cells.length) return xml
  const byRow = new Map<number, number[]>()
  for (const [r, c] of cells) { const l = byRow.get(r + 1); if (l) l.push(c); else byRow.set(r + 1, [c]) }
  const sd = /<sheetData\b[^>]*\/>|<sheetData\b[^>]*>([\s\S]*?)<\/sheetData>/.exec(xml)
  if (!sd) return xml
  const rows: { r: number; xml: string }[] = []
  for (const m of (sd[1] ?? '').matchAll(/<row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g)) {
    const r = Number(/\br="(\d+)"/.exec(m[1])?.[1])
    const add = byRow.get(r)
    if (!add) { rows.push({ r, xml: m[0] }); continue }
    byRow.delete(r)
    const items: { c: number; xml: string }[] = [...(m[2] ?? '').matchAll(/<c\b[^>]*?(?:\/>|>[\s\S]*?<\/c>)/g)].map(c => {
      const ref = /\br="([A-Z]+)\d+"/.exec(c[0])?.[1] ?? 'A'
      let n = 0
      for (const ch of ref) n = n * 26 + ch.charCodeAt(0) - 64
      return { c: n - 1, xml: c[0] }
    })
    for (const c of add) items.push({ c, xml: `<c r="${colToLetters(c)}${r}"/>` })
    items.sort((a, b) => a.c - b.c)
    rows.push({ r, xml: `<row${m[1]}>${items.map(i => i.xml).join('')}</row>` })
  }
  for (const [r, cs] of byRow) rows.push({ r, xml: `<row r="${r}">${cs.sort((a, b) => a - b).map(c => `<c r="${colToLetters(c)}${r}"/>`).join('')}</row>` })
  rows.sort((a, b) => a.r - b.r)
  return xml.slice(0, sd.index) + `<sheetData>${rows.map(r => r.xml).join('')}</sheetData>` + xml.slice(sd.index + sd[0].length)
}

/** Concatenate chunks into one buffer (JSZip input), releasing the chunk list as it goes. */
export function concatParts(prefix: Uint8Array, parts: Uint8Array[], suffix: Uint8Array): Uint8Array {
  let total = prefix.length + suffix.length
  for (const p of parts) total += p.length
  const out = new Uint8Array(total)
  out.set(prefix, 0)
  let at = prefix.length
  for (let i = 0; i < parts.length; i++) {
    out.set(parts[i], at)
    at += parts[i].length
    parts[i] = new Uint8Array(0)
  }
  out.set(suffix, at)
  return out
}
