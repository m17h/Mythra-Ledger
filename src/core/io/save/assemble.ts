/**
 * io-host side of the background save: turn a host sheet (skeleton head/tail + mappings) and its
 * encoded blocks into the worksheet part, as ordered chunks with stable cache keys.
 *
 * A block's XML depends on its content (block key) and on three small inputs: the style -> xf map,
 * the skeleton row attributes inside the block and the dynamic-array anchors inside the block.
 * The chunk key covers all four, so the zip writer reuses the block's compressed bytes whenever
 * none changed — XML is not even regenerated.
 */
import { formatRange } from '../../model/address'
import type { HostSheet } from '../xlsx'
import type { NativeRow } from '../sheetWriter'
import { BLOCK_ROWS, V_ERR, blockStrings, blockXml, nativeRowsInBlock, type EncodedBlock } from './blocks'
import type { LongStringCell } from '../longStrings'
import { richLookup, type RichTexts } from './richTexts'

export interface BlockBounds { minR: number; maxR: number; minC: number; maxC: number; hasDynamic: boolean; longStringCount?: number; longStrings?: LongStringCell[] }

/** What the host keeps between saves: encoded blocks by key, XML bounds by chunk key. */
export class HostCache {
  readonly blocks = new Map<string, EncodedBlock>()
  readonly bounds = new Map<string, BlockBounds>()
  private bytes = 0
  constructor(private maxBytes = 768 * 1024 * 1024, private maxEntries = 16384) {}
  putBlock(b: EncodedBlock): void {
    if (this.blocks.has(b.key)) return
    this.blocks.set(b.key, b)
    this.bytes += size(b)
    while ((this.bytes > this.maxBytes && this.blocks.size > 1) || this.blocks.size > this.maxEntries) {
      const [k, old] = this.blocks.entries().next().value as [string, EncodedBlock]
      this.blocks.delete(k)
      this.bytes -= size(old)
    }
  }
  putBounds(key: string, bounds: BlockBounds): void {
    this.bounds.delete(key)
    this.bounds.set(key, bounds)
    while (this.bounds.size > this.maxEntries) this.bounds.delete(this.bounds.keys().next().value!)
  }
  /** Forget every block of a document (key prefix `${docId}:`). */
  drop(docId: string): void {
    for (const [k, b] of this.blocks) if (k.startsWith(docId + ':')) { this.blocks.delete(k); this.bytes -= size(b) }
    for (const k of this.bounds.keys()) if (k.startsWith(docId + ':')) this.bounds.delete(k)
  }
}
const size = (b: EncodedBlock) => b.rows.byteLength * 2 + b.vkind.byteLength + b.num.byteLength + b.style.byteLength + b.flags.byteLength + b.text.byteLength + b.offs.byteLength + b.str.byteLength * 3

function fnv(h: number, s: string): number {
  for (let i = 0; i < s.length; i++) h = Math.imul(h ^ s.charCodeAt(i), 16777619)
  return h
}

/** A block reference in a save request: new content, or a key the host already has. */
export type BlockRef = EncodedBlock | { ref: string; block: number }
export const isRef = (b: BlockRef): b is { ref: string; block: number } => (b as { ref?: string }).ref !== undefined

export class MissingBlocksError extends Error {
  constructor(readonly keys: string[]) { super(`io-host is missing ${keys.length} cached block(s)`) }
}

export interface AssembledSheet {
  chunks: Uint8Array[]
  /** Cache keys per chunk (undefined: hash the content). */
  keys: (string | undefined)[]
  hasDynamic: boolean
  longStringCount: number
  longStrings: LongStringCell[]
  /** Chunk keys whose compressed bytes the zip cache does not have yet are generated lazily. */
  stats: { blocks: number; reused: number }
}

/** One block whose XML must be (re)generated: everything a worker needs, nothing shared. */
export interface RenderJob {
  key: string
  block: EncodedBlock
  /** Skeleton rows of the block: [1-based row, attribute text]. */
  native: [number, string][]
  xf: [number, number][]
  dynamic: string[]
  dynamicRanges: Record<string, string>
  rich?: RichTexts
  pictures?: [string, number][]
}
export interface RenderResult { key: string; xml: Uint8Array; bounds: BlockBounds }
/** Renders jobs (inline, or on a worker pool); results may come back in any order. */
export type BlockRenderer = (jobs: RenderJob[]) => Promise<RenderResult[]>

const emptyBlock = (bi: number): EncodedBlock => ({ key: '', block: bi, n: 0, rows: new Int32Array(0), cols: new Int32Array(0), vkind: new Uint8Array(0), num: new Float64Array(0), style: new Int32Array(0), flags: new Uint8Array(0), text: new Uint8Array(0), offs: new Int32Array(1), str: new Int32Array(0), fml: new Int32Array(0), arr: new Int32Array(0) })

/** Render one job (what a worker runs). */
export function renderJob(job: RenderJob, formulaToFile: (f: string) => string): RenderResult {
  const nativeRows = new Map<number, NativeRow>(job.native.map(([r, attrs]) => [r, { attrs }]))
  const xfMap = new Map(job.xf)
  const out = blockXml(job.block, blockStrings(job.block), job.native.map(n => n[0]), { xf: id => xfMap.get(id) ?? 0, nativeRows, formulaToFile, dynamic: new Set(job.dynamic), dynamicRanges: job.dynamicRanges, rich: richLookup(job.rich), pictures: job.pictures && new Map(job.pictures) })
  return { key: job.key, xml: new TextEncoder().encode(out.xml), bounds: { minR: out.minR, maxR: out.maxR, minC: out.minC, maxC: out.maxC, hasDynamic: out.hasDynamic, ...(out.longStringCount ? { longStringCount: out.longStringCount, longStrings: out.longStrings } : {}) } }
}

export const inlineRenderer = (formulaToFile: (f: string) => string): BlockRenderer => async jobs => jobs.map(j => renderJob(j, formulaToFile))

/**
 * Build the worksheet part. `compressedHas(key)` tells whether the zip writer can reuse a chunk's
 * compressed bytes by key; such chunks are passed as empty placeholders (their XML is not built).
 * Blocks whose XML must be built go to `render` together (parallel on the io-host's pool).
 */
export interface SheetChunk { data: Uint8Array; key?: string }
export interface StreamingSheet extends Omit<AssembledSheet, 'chunks' | 'keys'> { chunks: AsyncIterable<SheetChunk> }

/** Plan dimensions from typed coordinates, then render at most eight blocks at a time. */
export async function streamSheet(hs: HostSheet, refs: BlockRef[], cache: HostCache, render: BlockRenderer, compressedHas: (key: string) => { size: number } | undefined): Promise<StreamingSheet> {
  const enc = new TextEncoder()
  const nativeRows = new Map<number, NativeRow>(hs.nativeRows)
  const sortedNative = [...nativeRows.keys()].sort((a, b) => a - b)
  let xfHash = 2166136261
  for (const [id, xf] of hs.xf) xfHash = fnv(xfHash, `${id}=${xf};`)
  // Formatted texts: only blocks using one of their styles depend on them.
  const richStyles = new Set(hs.rich?.styles.map(([id]) => id))
  const richHash = hs.rich ? '|' + (fnv(2166136261, JSON.stringify(hs.rich)) >>> 0).toString(36) : ''
  const hasRich = (b: EncodedBlock | undefined) => !!b && richStyles.size > 0 && b.style.some((s) => richStyles.has(s))
  // Likewise only blocks with errors (which pictures in cells are) depend on the numbers of the pictures.
  const pictureHash = hs.pictures ? '|p' + (fnv(2166136261, JSON.stringify(hs.pictures)) >>> 0).toString(36) : ''
  const hasPictures = (b: EncodedBlock | undefined) => !!b && !!hs.pictures && b.vkind.includes(V_ERR)
  // Dynamic anchors by block.
  const dynByBlock = new Map<number, string[]>()
  for (const a of [...hs.dynamic].sort()) {
    const m = /^[A-Z]+(\d+)$/.exec(a)
    if (!m) continue
    const b = Math.floor((Number(m[1]) - 1) / BLOCK_ROWS)
    let l = dynByBlock.get(b)
    if (!l) dynByBlock.set(b, (l = []))
    l.push(a)
  }
  const missing: string[] = []
  const blocks: EncodedBlock[] = []
  for (const r of refs) {
    if (isRef(r)) { const b = cache.blocks.get(r.ref); if (b) blocks.push(b); else missing.push(r.ref) }
    else { cache.putBlock(r); blocks.push(r) }
  }
  if (missing.length) throw new MissingBlocksError(missing)
  // Native rows in blocks that have no cells still need writing: add empty pseudo-blocks.
  const byBlock = new Map(blocks.map(b => [b.block, b]))
  const order = [...new Set([...byBlock.keys(), ...sortedNative.map(r => Math.floor((r - 1) / BLOCK_ROWS))])].sort((a, b) => a - b)
  const keys: string[] = []
  const jobs: RenderJob[] = []
  const placeholder = new Set<string>()
  const inFlightBounds = new Map<string, BlockBounds>()
  let reused = 0
  for (const bi of order) {
    const b = byBlock.get(bi)
    const native = nativeRowsInBlock(sortedNative, bi).map(r => [r, nativeRows.get(r)!.attrs] as [number, string])
    let nh = 2166136261
    for (const [r, attrs] of native) nh = fnv(nh, `${r}${attrs};`)
    const dyn = dynByBlock.get(bi) ?? []
    const dh = fnv(2166136261, dyn.map(a => `${a}>${hs.dynamicRanges[a] ?? ''};`).join(''))
    const key = `${b ? b.key : `${hs.sheetId}:native:${bi}`}|${(xfHash >>> 0).toString(36)}|${(nh >>> 0).toString(36)}|${(dh >>> 0).toString(36)}${hasRich(b) ? richHash : ''}${hasPictures(b) ? pictureHash : ''}`
    keys.push(key)
    const bounds = cache.bounds.get(key)
    if (bounds && compressedHas(key)) { inFlightBounds.set(key, bounds); placeholder.add(key); reused++; continue }
    jobs.push({ key, block: b ?? emptyBlock(bi), native, xf: hs.xf, dynamic: dyn, dynamicRanges: Object.fromEntries(dyn.map(a => [a, hs.dynamicRanges[a]])) as Record<string, string>, ...(hasRich(b) ? { rich: hs.rich } : {}), ...(hasPictures(b) ? { pictures: hs.pictures } : {}) })
  }
  const jobByKey = new Map(jobs.map(j => [j.key, j]))
  let minR = Infinity, maxR = -1, minC = Infinity, maxC = -1
  for (const key of keys) {
    let bounds = inFlightBounds.get(key)
    if (!bounds) {
      const b = jobByKey.get(key)!.block
      let lo = Infinity, hi = -1
      for (let i = 0; i < b.n; i++) { lo = Math.min(lo, b.cols[i]); hi = Math.max(hi, b.cols[i]) }
      bounds = { minR: b.n ? b.rows[0] : -1, maxR: b.n ? b.rows[b.n - 1] : -1, minC: b.n ? lo : -1, maxC: hi, hasDynamic: false }
      inFlightBounds.set(key, bounds)
    }
    if (bounds.maxR >= 0) {
      minR = Math.min(minR, bounds.minR); maxR = Math.max(maxR, bounds.maxR)
      minC = Math.min(minC, bounds.minC); maxC = Math.max(maxC, bounds.maxC)
    }
  }
  const dimension = maxR < 0 ? 'A1' : formatRange({ start: { row: minR, col: minC }, end: { row: maxR, col: maxC } })
  const head = hs.head.replace(/<dimension\b[^>]*\/>/, () => `<dimension ref="${dimension}"/>`)
  const result: StreamingSheet = { chunks: generate(), hasDynamic: false, longStringCount: 0, longStrings: [], stats: { blocks: order.length, reused } }
  async function* generate(): AsyncGenerator<SheetChunk> {
    yield { data: enc.encode(head + '<sheetData>') }
    for (let at = 0; at < keys.length; at += 8) {
      const batch = keys.slice(at, at + 8), pending = batch.map(key => jobByKey.get(key)).filter((j): j is RenderJob => !!j)
      const rendered = new Map<string, Uint8Array>()
      for (const r of pending.length ? await render(pending) : []) {
        rendered.set(r.key, r.xml); inFlightBounds.set(r.key, r.bounds); cache.putBounds(r.key, r.bounds)
      }
      for (const key of batch) {
        const bounds = inFlightBounds.get(key)!, data = rendered.get(key)
        if (!data && !placeholder.has(key)) throw new Error(`Block ${key} was not rendered`)
        result.hasDynamic ||= bounds.hasDynamic
        result.longStringCount += bounds.longStringCount ?? 0
        result.longStrings.push(...(bounds.longStrings ?? []).slice(0, Math.max(0, 20 - result.longStrings.length)))
        yield { data: data ?? new Uint8Array(0), key }
        rendered.delete(key)
      }
    }
    yield { data: enc.encode('</sheetData>' + hs.tail) }
  }
  return result
}

/** Compatibility collector for exports/tests needing in-memory package parts. */
export async function assembleSheet(hs: HostSheet, refs: BlockRef[], cache: HostCache, render: BlockRenderer, compressedHas: (key: string) => { size: number } | undefined): Promise<AssembledSheet> {
  const stream = await streamSheet(hs, refs, cache, render, compressedHas)
  const chunks: Uint8Array[] = [], keys: (string | undefined)[] = []
  for await (const chunk of stream.chunks) { chunks.push(chunk.data); keys.push(chunk.key) }
  return { chunks, keys, hasDynamic: stream.hasDynamic, longStringCount: stream.longStringCount, longStrings: stream.longStrings, stats: stream.stats }
}
