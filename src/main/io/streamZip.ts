/** ZIP32 streaming writer: bounded deflate lookahead, data descriptors, small central directory. */
import { crc32, crc32Combine, DeflateScheduler, encodeCachedBlock, preflightZipMetadata, splitBlocks, type CachedBlock, type PackagePart, type ZipChunk, type ZipOptions } from './zipWriter'

export interface StreamingPart extends Omit<PackagePart, 'data'> { data: AsyncIterable<ZipChunk>; size?: number }
export type ZipPart = PackagePart | StreamingPart
const isStream = (part: ZipPart): part is StreamingPart => Symbol.asyncIterator in part.data
const LIMIT = 0xfffffffe

async function* source(part: ZipPart, blockSize: number): AsyncGenerator<ZipChunk> {
  if (isStream(part)) yield* part.data
  else yield* splitBlocks(part, blockSize)
}
async function* compressed(part: ZipPart, options: ZipOptions, scheduler: DeflateScheduler): AsyncGenerator<CachedBlock> {
  const iterator = source(part, options.blockSize ?? 1 << 20)[Symbol.asyncIterator]()
  const pending: { promise: Promise<CachedBlock>; bytes: number }[] = []
  let done = false, bytes = 0
  try {
    while (!done || pending.length) {
      while (!done && pending.length < scheduler.limit && bytes < 32 * 1024 * 1024) {
        const next = await iterator.next()
        if (next.done) { done = true; break }
        const promise = encodeCachedBlock(next.value, options.level ?? 6, options.cache, scheduler)
        promise.catch(() => {}) // queued jobs may reject before reaching the front
        pending.push({ promise, bytes: next.value.data.length }); bytes += next.value.data.length
      }
      if (pending.length) { const p = pending.shift()!; const out = await p.promise; bytes -= p.bytes; yield out }
    }
  } finally {
    await iterator.return?.(undefined)
    await Promise.allSettled(pending.map(p => p.promise))
  }
}

export async function* streamZip(parts: AsyncIterable<ZipPart> | Iterable<ZipPart>, options: ZipOptions = {}): AsyncGenerator<Uint8Array> {
  const scheduler = new DeflateScheduler(options.concurrency ?? 16), directory: Buffer[] = [], names = new Set<string>()
  let offset = 0, entries = 0
  const advance = (n: number) => { offset += n; if (offset > LIMIT) throw new Error('Workbook exceeds the 4 GB ZIP32 file limit; ZIP64 is not supported') }
  for await (const part of parts) {
    if (++entries >= 0xffff) throw new Error('Workbook has too many ZIP entries (maximum 65,534; ZIP64 is not supported)')
    if (names.has(part.name)) throw new Error(`Duplicate ZIP part ${part.name}`)
    names.add(part.name)
    const knownSize = isStream(part) ? part.size ?? 0 : (Array.isArray(part.data) ? part.data : [part.data]).reduce((n, b) => n + b.length, 0)
    preflightZipMetadata([{ name: part.name, size: knownSize }])
    const name = Buffer.from(part.name, 'utf8'), localOffset = offset, method = part.store ? 0 : 8
    const local = Buffer.alloc(30)
    local.writeUInt32LE(0x04034b50, 0); local.writeUInt16LE(20, 4)
    local.writeUInt16LE(0x0808, 6); local.writeUInt16LE(method, 8); local.writeUInt16LE(33, 12)
    local.writeUInt16LE(name.length, 26)
    advance(local.length + name.length); yield local; yield name
    let crc = 0, size = 0, csize = 0
    if (part.store) {
      for await (const b of source(part, options.blockSize ?? 1 << 20)) {
        crc = crc32(b.data, crc); size += b.data.length; csize += b.data.length
        if (size > LIMIT) throw new Error('Workbook ZIP32 part exceeds 4 GB; ZIP64 is not supported')
        advance(b.data.length); yield b.data
      }
    } else {
      for await (const b of compressed(part, options, scheduler)) {
        crc = size === 0 ? b.crc : crc32Combine(crc, b.crc, b.size)
        size += b.size; csize += b.deflated.length
        if (size > LIMIT || csize > LIMIT) throw new Error('Workbook ZIP32 part exceeds 4 GB; ZIP64 is not supported')
        advance(b.deflated.length); yield b.deflated
      }
      const final = new Uint8Array([3, 0]); csize += final.length; advance(final.length); yield final
    }
    const descriptor = Buffer.alloc(16)
    descriptor.writeUInt32LE(0x08074b50, 0); descriptor.writeUInt32LE(crc >>> 0, 4)
    descriptor.writeUInt32LE(csize, 8); descriptor.writeUInt32LE(size, 12)
    advance(descriptor.length); yield descriptor
    const cd = Buffer.alloc(46)
    cd.writeUInt32LE(0x02014b50, 0); cd.writeUInt16LE(20, 4); cd.writeUInt16LE(20, 6)
    cd.writeUInt16LE(0x0808, 8); cd.writeUInt16LE(method, 10); cd.writeUInt16LE(33, 14)
    cd.writeUInt32LE(crc >>> 0, 16); cd.writeUInt32LE(csize, 20); cd.writeUInt32LE(size, 24)
    cd.writeUInt16LE(name.length, 28); cd.writeUInt32LE(localOffset, 42)
    directory.push(cd, name)
  }
  const cdStart = offset
  for (const chunk of directory) { advance(chunk.length); yield chunk }
  const end = Buffer.alloc(22)
  end.writeUInt32LE(0x06054b50, 0); end.writeUInt16LE(entries, 8); end.writeUInt16LE(entries, 10)
  end.writeUInt32LE(offset - cdStart, 12); end.writeUInt32LE(cdStart, 16)
  advance(end.length); yield end
}
