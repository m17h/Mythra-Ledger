/**
 * Fast zip (OOXML package) writer for the main process / io-host. Plain Node, no Electron.
 *
 * Big parts are split into blocks that deflate independently and in parallel on libuv's thread
 * pool (zlib's async API): each block is a raw deflate stream ended with Z_FULL_FLUSH (byte
 * aligned, no BFINAL, no back-references across blocks), so the blocks concatenate into one valid
 * deflate stream once a final empty block is appended. Per-block CRC-32s are combined
 * (crc32Combine) so no thread re-reads the whole part.
 *
 * `BlockCache` keeps each block's compressed bytes keyed by a content hash, so resaving unchanged
 * content costs a hash per block and no deflate.
 */
import * as zlib from 'node:zlib'
import { promisify } from 'node:util'
import { createHash } from 'node:crypto'

const deflateRaw = promisify(zlib.deflateRaw) as (buf: Uint8Array, opts: zlib.ZlibOptions) => Promise<Buffer>

/** One part of the package. `data` may be split into chunks (never concatenated here). */
export interface PackagePart {
  name: string
  data: Uint8Array | Uint8Array[]
  /** Store without compression (already-compressed media). */
  store?: boolean
  /**
   * Optional stable identities for the chunks of `data` (same length as the chunk list): a chunk
   * whose key matches a cached block reuses its compressed bytes without hashing the content.
   * Callers must change the key whenever the chunk's content changes.
   */
  chunkKeys?: (string | undefined)[]
}

export class MissingChunkError extends Error {
  constructor(readonly key: string) { super(`Compressed chunk ${key} is no longer cached`) }
}

export interface ZipOptions {
  level?: number
  /** Uncompressed block size for parallel deflate. */
  blockSize?: number
  cache?: BlockCache
  /** Max deflate jobs in flight. */
  concurrency?: number
}

// ---------------------------------------------------------------------------
// CRC-32 (zlib.crc32 when available — Node ≥ 22.2 — otherwise a table implementation)
// ---------------------------------------------------------------------------
let table: Int32Array | null = null
function crcTable(): Int32Array {
  if (table) return table
  table = new Int32Array(256)
  for (let n = 0; n < 256; n++) {
    let c = n
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1
    table[n] = c
  }
  return table
}
export function crc32(data: Uint8Array, prev = 0): number {
  const native = (zlib as unknown as { crc32?: (d: Uint8Array, v?: number) => number }).crc32
  if (native) return native(data, prev) >>> 0
  const t = crcTable()
  let c = ~prev
  for (let i = 0; i < data.length; i++) c = t[(c ^ data[i]) & 0xff] ^ (c >>> 8)
  return ~c >>> 0
}

// GF(2) matrix method from zlib's crc32_combine.
function gf2Times(mat: Uint32Array, vec: number): number {
  let sum = 0
  for (let i = 0; vec; i++, vec >>>= 1) if (vec & 1) sum ^= mat[i]
  return sum >>> 0
}
function gf2Square(square: Uint32Array, mat: Uint32Array): void {
  for (let n = 0; n < 32; n++) square[n] = gf2Times(mat, mat[n])
}
/** CRC of A‖B from crc(A), crc(B) and len(B). */
export function crc32Combine(crc1: number, crc2: number, len2: number): number {
  if (len2 <= 0) return crc1 >>> 0
  const even = new Uint32Array(32)
  const odd = new Uint32Array(32)
  odd[0] = 0xedb88320
  let row = 1
  for (let n = 1; n < 32; n++) { odd[n] = row; row <<= 1 }
  gf2Square(even, odd)
  gf2Square(odd, even)
  let c1 = crc1 >>> 0
  let len = len2
  do {
    gf2Square(even, odd)
    if (len & 1) c1 = gf2Times(even, c1)
    len = Math.floor(len / 2)
    if (!len) break
    gf2Square(odd, even)
    if (len & 1) c1 = gf2Times(odd, c1)
    len = Math.floor(len / 2)
  } while (len)
  return (c1 ^ crc2) >>> 0
}

// ---------------------------------------------------------------------------
// Block cache
// ---------------------------------------------------------------------------
export interface CachedBlock { deflated: Uint8Array; crc: number; size: number; used?: number }

/** Compressed blocks from earlier saves, by content hash (and optional caller key). LRU-bounded. */
export class BlockCache {
  private byHash = new Map<string, CachedBlock>()
  private byKey = new Map<string, string>()
  private bytes = 0
  private clock = 0
  hits = 0
  misses = 0
  constructor(private maxBytes = 256 * 1024 * 1024, private maxKeys = 32768) {}
  /** Whether `key` is cached (no LRU touch); returns its uncompressed size. */
  peekKey(key: string): { size: number } | undefined {
    const h = this.byKey.get(key)
    const b = h ? this.byHash.get(h) : undefined
    return b ? { size: b.size } : undefined
  }
  getKey(key: string): CachedBlock | undefined {
    const h = this.byKey.get(key)
    const b = h ? this.byHash.get(h) : undefined
    if (b) b.used = ++this.clock
    return b
  }
  get(hash: string): CachedBlock | undefined {
    const b = this.byHash.get(hash)
    if (b) b.used = ++this.clock
    return b
  }
  put(hash: string, block: Omit<CachedBlock, 'used'>, key?: string): void {
    if (!this.byHash.has(hash)) {
      this.byHash.set(hash, { ...block, used: ++this.clock })
      this.bytes += block.deflated.length
    }
    if (key) {
      this.byKey.delete(key)
      this.byKey.set(key, hash)
      while (this.byKey.size > this.maxKeys) this.byKey.delete(this.byKey.keys().next().value!)
    }
    if (this.bytes > this.maxBytes) this.evict()
  }
  private evict(): void {
    const entries = [...this.byHash.entries()].sort((a, b) => (a[1].used ?? 0) - (b[1].used ?? 0))
    const drop = new Set<string>()
    for (const [h, b] of entries) {
      if (this.bytes <= this.maxBytes * 0.75) break
      this.byHash.delete(h)
      this.bytes -= b.deflated.length
      drop.add(h)
    }
    for (const [k, h] of this.byKey) if (drop.has(h)) this.byKey.delete(k)
  }
  clear(): void { this.byHash.clear(); this.byKey.clear(); this.bytes = 0 }
  dropPrefix(prefix: string): void { for (const key of this.byKey.keys()) if (key.startsWith(prefix)) this.byKey.delete(key) }
  get size(): number { return this.bytes }
}

const hashOf = (data: Uint8Array) => createHash('sha1').update(data).digest('base64')
const FINAL_EMPTY_BLOCK = new Uint8Array([0x03, 0x00])

/** Bounded-concurrency map. */
async function pool<T, R>(items: T[], limit: number, fn: (item: T, index: number) => Promise<R>): Promise<R[]> {
  const out: R[] = new Array(items.length)
  let next = 0
  const run = async () => {
    while (next < items.length) {
      const i = next++
      out[i] = await fn(items[i], i)
    }
  }
  await Promise.all(Array.from({ length: Math.min(limit, items.length) }, run))
  return out
}

export interface ZipChunk { data: Uint8Array; key?: string }
type Block = ZipChunk
interface EncodedPart { name: Buffer; method: 0 | 8; crc: number; size: number; csize: number; chunks: Uint8Array[] }

export function splitBlocks(part: PackagePart, blockSize: number): Block[] {
  const list = Array.isArray(part.data) ? part.data : [part.data]
  const out: Block[] = []
  list.forEach((chunk, i) => {
    const key = part.chunkKeys?.[i]
    if (key) { out.push({ data: chunk, key }); return }
    if (chunk.length <= blockSize * 1.5) { if (chunk.length) out.push({ data: chunk }); return }
    for (let at = 0; at < chunk.length; at += blockSize) out.push({ data: chunk.subarray(at, Math.min(chunk.length, at + blockSize)) })
  })
  return out
}

/** A single scheduler per ZIP, shared across every part (not 16 jobs per worksheet/media part). */
export class DeflateScheduler {
  private active = 0
  private waiting: (() => void)[] = []
  constructor(readonly limit = 16) { if (!Number.isInteger(limit) || limit < 1 || limit > 256) throw new Error('Invalid ZIP compression concurrency') }
  async run<T>(job: () => Promise<T>): Promise<T> {
    if (this.active < this.limit) this.active++
    else await new Promise<void>(resolve => this.waiting.push(resolve))
    try { return await job() }
    finally { const next = this.waiting.shift(); if (next) next(); else this.active-- }
  }
}
export async function encodeCachedBlock(b: ZipChunk, level: number, cache: BlockCache | undefined, scheduler: DeflateScheduler): Promise<CachedBlock> {
  const keyed = b.key ? cache?.getKey(b.key) : undefined
  if (keyed && (b.data.length === 0 || keyed.size === b.data.length)) { cache!.hits++; return keyed }
  if (b.key && b.data.length === 0) throw new MissingChunkError(b.key)
  const hash = cache ? hashOf(b.data) : ''
  const hit = cache?.get(hash)
  if (hit) { cache!.hits++; if (b.key) cache!.put(hash, hit, b.key); return hit }
  const deflated = await scheduler.run(() => deflateRaw(b.data, { level, finishFlush: zlib.constants.Z_FULL_FLUSH }))
  const block = { deflated, crc: crc32(b.data), size: b.data.length }
  if (cache) { cache.misses++; cache.put(hash, block, b.key) }
  return block
}

async function encodePart(part: PackagePart, opts: Required<Omit<ZipOptions, 'cache'>> & { cache?: BlockCache }, scheduler: DeflateScheduler): Promise<EncodedPart> {
  const name = Buffer.from(part.name, 'utf8')
  const blocks = splitBlocks(part, opts.blockSize)
  if (part.store) {
    let crc = 0, size = 0
    for (const b of blocks) { crc = crc32(b.data, crc); size += b.data.length }
    return { name, method: 0, crc, size, csize: size, chunks: blocks.map(b => b.data) }
  }
  const cache = opts.cache
  const done = await pool(blocks, opts.concurrency, b => encodeCachedBlock(b, opts.level, cache, scheduler))
  let crc = 0, size = 0, csize = FINAL_EMPTY_BLOCK.length
  const chunks: Uint8Array[] = []
  for (const d of done) {
    crc = size === 0 ? d.crc : crc32Combine(crc, d.crc, d.size)
    size += d.size
    csize += d.deflated.length
    chunks.push(d.deflated)
  }
  chunks.push(FINAL_EMPTY_BLOCK)
  return { name, method: 8, crc, size, csize, chunks }
}

// Fixed DOS timestamp (1980-01-01 00:00) keeps output deterministic; Excel ignores it.
const DOS_TIME = 0
const DOS_DATE = (0 << 9) | (1 << 5) | 1
const ZIP32_MAX = 0xfffffffe
export function preflightZipMetadata(entries: { name: string; size: number; stored?: boolean }[]): void {
  if (entries.length >= 0xffff) throw new Error('Workbook has too many ZIP entries (maximum 65,534; ZIP64 is not supported)')
  let storedBytes = 22
  for (const entry of entries) {
    const nameBytes = Buffer.byteLength(entry.name, 'utf8')
    if (nameBytes > 0xffff) throw new Error('Workbook ZIP part name is too long')
    if (!Number.isSafeInteger(entry.size) || entry.size < 0 || entry.size > ZIP32_MAX) throw new Error(`Workbook part "${entry.name}" exceeds the 4 GB ZIP32 limit; ZIP64 is not supported`)
    storedBytes += 76 + nameBytes * 2 + (entry.stored ? entry.size : 0)
    if (storedBytes > ZIP32_MAX) throw new Error('Workbook exceeds the 4 GB ZIP32 file limit; ZIP64 is not supported')
  }
}

/**
 * Build a zip from package parts. Returns the file as a list of chunks (write them in order; the
 * deflated blocks are never copied into one big buffer).
 */
export async function buildZip(parts: PackagePart[], options: ZipOptions = {}): Promise<{ chunks: Uint8Array[]; bytes: number }> {
  preflightZipMetadata(parts.map(part => ({ name: part.name, stored: part.store, size: (Array.isArray(part.data) ? part.data : [part.data]).reduce((size, chunk, i) => size + (chunk.length || (part.chunkKeys?.[i] ? options.cache?.peekKey(part.chunkKeys[i]!)?.size ?? 0 : 0)), 0) })))
  const opts = { level: options.level ?? 6, blockSize: options.blockSize ?? 1 << 20, concurrency: options.concurrency ?? 16, cache: options.cache }
  const scheduler = new DeflateScheduler(opts.concurrency)
  const encoded = await Promise.all(parts.map(p => encodePart(p, opts, scheduler)))
  const chunks: Uint8Array[] = []
  const central: Buffer[] = []
  let offset = 0
  for (const e of encoded) {
    if (e.size > 0xfffffffe || e.csize > 0xfffffffe || offset > 0xfffffffe) throw new Error('Workbook too large for a zip without ZIP64')
    const local = Buffer.alloc(30)
    local.writeUInt32LE(0x04034b50, 0)
    local.writeUInt16LE(20, 4) // version needed
    local.writeUInt16LE(0x0800, 6) // UTF-8 names
    local.writeUInt16LE(e.method, 8)
    local.writeUInt16LE(DOS_TIME, 10)
    local.writeUInt16LE(DOS_DATE, 12)
    local.writeUInt32LE(e.crc >>> 0, 14)
    local.writeUInt32LE(e.csize, 18)
    local.writeUInt32LE(e.size, 22)
    local.writeUInt16LE(e.name.length, 26)
    local.writeUInt16LE(0, 28)
    const cd = Buffer.alloc(46)
    cd.writeUInt32LE(0x02014b50, 0)
    cd.writeUInt16LE(20, 4) // version made by
    cd.writeUInt16LE(20, 6)
    cd.writeUInt16LE(0x0800, 8)
    cd.writeUInt16LE(e.method, 10)
    cd.writeUInt16LE(DOS_TIME, 12)
    cd.writeUInt16LE(DOS_DATE, 14)
    cd.writeUInt32LE(e.crc >>> 0, 16)
    cd.writeUInt32LE(e.csize, 20)
    cd.writeUInt32LE(e.size, 24)
    cd.writeUInt16LE(e.name.length, 28)
    cd.writeUInt32LE(offset, 42)
    central.push(cd, e.name)
    chunks.push(local, e.name, ...e.chunks)
    offset += 30 + e.name.length + e.csize
  }
  const cdStart = offset
  let cdSize = 0
  for (const b of central) { chunks.push(b); cdSize += b.length }
  if (cdStart + cdSize + 22 > ZIP32_MAX) throw new Error('Workbook exceeds the 4 GB ZIP32 file limit; ZIP64 is not supported')
  const end = Buffer.alloc(22)
  end.writeUInt32LE(0x06054b50, 0)
  end.writeUInt16LE(encoded.length, 8)
  end.writeUInt16LE(encoded.length, 10)
  end.writeUInt32LE(cdSize, 12)
  end.writeUInt32LE(cdStart, 16)
  chunks.push(end)
  return { chunks, bytes: cdStart + cdSize + 22 }
}
