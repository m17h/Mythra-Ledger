/**
 * Minimal zip reader for xlsx packages: central directory parsing and (streaming) inflate with the
 * platform's native DecompressionStream ('deflate-raw': Chromium renderer/worker, Node ≥ 18).
 * Pure TS; no Node Buffer, no DOM beyond the standard streams API.
 */
import { crc32 } from './crc32'

export interface ZipEntry {
  name: string
  /** 0 = stored, 8 = deflate. */
  method: number
  compressedSize: number
  size: number
  /** Offset of the local file header. */
  localOffset: number
  crc: number
}

export class ZipError extends Error {}
export interface ZipReadLimits { maxEntries: number; maxEntryBytes: number; maxTotalBytes: number }
export const ZIP_READ_LIMITS: Readonly<ZipReadLimits> = { maxEntries: 100_000, maxEntryBytes: 1024 ** 3, maxTotalBytes: 4 * 1024 ** 3 }
const safe = (n: number) => Number.isSafeInteger(n) && n >= 0

const u16 = (b: Uint8Array, o: number) => b[o] | (b[o + 1] << 8)
const u32 = (b: Uint8Array, o: number) => (b[o] | (b[o + 1] << 8) | (b[o + 2] << 16) | (b[o + 3] << 24)) >>> 0
const u64 = (b: Uint8Array, o: number) => u32(b, o) + u32(b, o + 4) * 2 ** 32

/** Parse the central directory (supports ZIP64 sizes/offsets). */
export function readCentralDirectory(bytes: Uint8Array, limits: ZipReadLimits = ZIP_READ_LIMITS): Map<string, ZipEntry> {
  const min = Math.max(0, bytes.length - 65557)
  let eocd = -1
  for (let i = bytes.length - 22; i >= min; i--) if (bytes[i] === 0x50 && u32(bytes, i) === 0x06054b50 && i + 22 + u16(bytes, i + 20) === bytes.length) { eocd = i; break }
  if (eocd < 0) throw new ZipError('Not a zip file (no end of central directory)')
  let count = u16(bytes, eocd + 10)
  let cdSize = u32(bytes, eocd + 12)
  let cdOffset = u32(bytes, eocd + 16)
  if (u16(bytes, eocd + 4) || u16(bytes, eocd + 6)) throw new ZipError('Multi-disk ZIP files are not supported')
  if (cdOffset === 0xffffffff || cdSize === 0xffffffff || count === 0xffff) {
    const loc = eocd - 20
    if (loc >= 0 && u32(bytes, loc) === 0x07064b50) {
      const z64 = u64(bytes, loc + 8)
      if (safe(z64) && z64 + 56 <= loc && u32(bytes, z64) === 0x06064b50) {
        if (u32(bytes, loc + 4) || u32(bytes, loc + 16) !== 1 || u32(bytes, z64 + 16) || u32(bytes, z64 + 20)) throw new ZipError('Multi-disk ZIP64 files are not supported')
        count = u64(bytes, z64 + 32)
        cdSize = u64(bytes, z64 + 40)
        cdOffset = u64(bytes, z64 + 48)
      }
    }
  }
  if (![count, cdSize, cdOffset].every(safe) || cdOffset + cdSize > eocd) throw new ZipError('Truncated zip central directory')
  if (count > limits.maxEntries) throw new ZipError(`ZIP resource limit: more than ${limits.maxEntries} entries`)
  const dec = new TextDecoder()
  const out = new Map<string, ZipEntry>()
  let p = cdOffset
  let total = 0
  for (let i = 0; i < count; i++) {
    if (p + 46 > cdOffset + cdSize || u32(bytes, p) !== 0x02014b50) throw new ZipError('Bad central directory entry')
    if (u16(bytes, p + 8) & 1) throw new ZipError('Encrypted ZIP files are not supported')
    const method = u16(bytes, p + 10)
    const crc = u32(bytes, p + 16)
    let csize = u32(bytes, p + 20)
    let size = u32(bytes, p + 24)
    const nameLen = u16(bytes, p + 28)
    const extraLen = u16(bytes, p + 30)
    const commentLen = u16(bytes, p + 32)
    let local = u32(bytes, p + 42)
    let name = dec.decode(bytes.subarray(p + 46, p + 46 + nameLen))
    if (name.startsWith('/')) name = name.slice(1)
    // ZIP64 extended information extra field.
    let e = p + 46 + nameLen
    const end = e + extraLen
    if (end + commentLen > cdOffset + cdSize) throw new ZipError('Truncated central directory fields')
    while (e + 4 <= end) {
      const id = u16(bytes, e), len = u16(bytes, e + 2)
      if (e + 4 + len > end) throw new ZipError('Truncated ZIP extra field')
      if (id === 0x0001) {
        let q = e + 4
        const required = Number(size === 0xffffffff) + Number(csize === 0xffffffff) + Number(local === 0xffffffff)
        if (len < required * 8) throw new ZipError('Truncated ZIP64 extended information')
        if (size === 0xffffffff) { size = u64(bytes, q); q += 8 }
        if (csize === 0xffffffff) { csize = u64(bytes, q); q += 8 }
        if (local === 0xffffffff) { local = u64(bytes, q); q += 8 }
      }
      e += 4 + len
    }
    if (![size, csize, local].every(safe) || local + 30 + csize > cdOffset) throw new ZipError('Invalid ZIP entry bounds')
    if (size > limits.maxEntryBytes || (total += size) > limits.maxTotalBytes) throw new ZipError('ZIP resource limit: uncompressed workbook is too large')
    if (out.has(name)) throw new ZipError(`Duplicate ZIP part ${name}`)
    if (!name.endsWith('/')) out.set(name, { name, method, compressedSize: csize, size, localOffset: local, crc })
    p = end + commentLen
  }
  return out
}

/** The compressed bytes of an entry (a view, no copy). */
export function entryData(bytes: Uint8Array, e: ZipEntry): Uint8Array {
  const p = e.localOffset
  if (!safe(p) || p + 30 > bytes.length || u32(bytes, p) !== 0x04034b50) throw new ZipError(`Bad local header for ${e.name}`)
  const start = p + 30 + u16(bytes, p + 26) + u16(bytes, p + 28)
  if (start + e.compressedSize > bytes.length) throw new ZipError(`Truncated entry ${e.name}`)
  return bytes.subarray(start, start + e.compressedSize)
}

type Decompressor = { readable: ReadableStream<Uint8Array>; writable: WritableStream<Uint8Array> }
const DS = (globalThis as unknown as { DecompressionStream?: new (format: string) => Decompressor }).DecompressionStream

/** Stream an entry's uncompressed bytes in chunks (native inflate). */
export async function* inflateChunks(bytes: Uint8Array, e: ZipEntry, signal?: { aborted: boolean }): AsyncGenerator<Uint8Array> {
  if (!safe(e.size) || e.size > ZIP_READ_LIMITS.maxEntryBytes) throw new ZipError('ZIP resource limit: entry is too large')
  const data = entryData(bytes, e)
  let count = 0, crc = 0
  const check = (chunk: Uint8Array) => {
    count += chunk.length
    if (count > e.size) throw new ZipError(`Uncompressed size mismatch for ${e.name}`)
    crc = crc32(chunk, crc)
  }
  const finish = () => { if (count !== e.size || crc !== e.crc) throw new ZipError(`ZIP CRC/size mismatch for ${e.name}`) }
  if (e.method === 0) {
    for (let at = 0; at < data.length; at += 1 << 20) {
      if (signal?.aborted) return
      const chunk = data.subarray(at, Math.min(data.length, at + (1 << 20)))
      check(chunk)
      yield chunk
    }
    if (!signal?.aborted) finish()
    return
  }
  if (e.method !== 8) throw new ZipError(`Unsupported compression method ${e.method} for ${e.name}`)
  if (!DS) throw new ZipError('DecompressionStream is not available')
  const ds = new DS('deflate-raw')
  const writer = ds.writable.getWriter()
  // Feed in slices so inflate output starts before the whole part is queued.
  const feed = (async () => {
    try {
      for (let at = 0; at < data.length; at += 1 << 18) {
        if (signal?.aborted) break
        await writer.write(data.subarray(at, Math.min(data.length, at + (1 << 18))))
      }
      await writer.close()
    } catch { /* the reader reports the error */ }
  })()
  const reader = ds.readable.getReader()
  try {
    for (;;) {
      const { value, done } = await reader.read()
      if (done) break
      if (signal?.aborted) { await reader.cancel().catch(() => {}); return }
      if (value?.length) { check(value); yield value }
    }
    if (!signal?.aborted) finish()
  } catch (error) {
    throw error instanceof ZipError ? error : new ZipError(`Could not inflate ${e.name}: ${error instanceof Error ? error.message : String(error)}`)
  } finally {
    // Early consumer exit or a size-limit error must release inflate backpressure first.
    await reader.cancel().catch(() => {})
    await feed
  }
}

/** Whole entry, uncompressed. */
export async function inflateEntry(bytes: Uint8Array, e: ZipEntry): Promise<Uint8Array> {
  const parts: Uint8Array[] = []
  let n = 0
  for await (const c of inflateChunks(bytes, e)) { parts.push(c); n += c.length }
  if (parts.length === 1) return parts[0]
  const out = new Uint8Array(n)
  let at = 0
  for (const p of parts) { out.set(p, at); at += p.length }
  return out
}

export async function inflateText(bytes: Uint8Array, e: ZipEntry | undefined): Promise<string> {
  if (!e) return ''
  return new TextDecoder().decode(await inflateEntry(bytes, e))
}

/** Resolve a relationship target relative to the part that owns the .rels file. */
export function resolveTarget(basePart: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1)
  const parts = basePart.split('/')
  parts.pop()
  for (const seg of target.split('/')) {
    if (seg === '..') parts.pop()
    else if (seg && seg !== '.') parts.push(seg)
  }
  return parts.join('/')
}

/** The .rels part of a package part (xl/worksheets/sheet1.xml -> xl/worksheets/_rels/sheet1.xml.rels). */
export const relsPathOf = (part: string) => part.replace(/([^/]+)$/, '_rels/$1.rels')
