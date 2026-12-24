/**
 * io-host save core (plain Node: runs inside the utility process, and in-process for tests and as
 * the main-process fallback). Assembles host sheets from encoded blocks, zips with parallel deflate
 * and the compressed-block cache, and replaces the target file durably.
 */
import { toFileFormula } from '../../../core/engine/fileformat'
import type { XlsxPart, HostSheet } from '../../../core/io/xlsx'
import { assembleSheet, HostCache, inlineRenderer, type BlockRef, type BlockRenderer } from '../../../core/io/save/assemble'
import { isRef } from '../../../core/io/save/assemble'
import { BlockCache, buildZip, MissingChunkError, type PackagePart } from '../zipWriter'
import { atomicWrite } from '../atomicFile'
import { createHash } from 'node:crypto'
import { encryptPackage } from '../../crypto/office'
import { streamSheet, MissingBlocksError } from '../../../core/io/save/assemble'
import { streamZip, type ZipPart } from '../streamZip'
import { preflightZipMetadata } from '../zipWriter'
import { longStringNotice, type SheetLongStrings } from '../../../core/io/longStrings'

export interface HostSaveRequest {
  docId: string
  /** Main/port-assigned owner, never accepted from renderer request data. */
  namespace?: string
  /** Absolute path approved by the main process. */
  path: string
  parts: XlsxPart[]
  hostSheets: HostSheet[]
  blocks: Record<string, BlockRef[]>
  level?: number
  /** Encrypt the file with this password (set by main only, never taken from a renderer's request). */
  encrypt?: string
}

export interface HostSaveResult { bytes: number; ms: number; blocks: number; reusedBlocks: number; cacheHits: number; cacheMisses: number; sha256?: string; notice?: string; xmlWorkers?: number; xmlWorkerJobs?: number; xmlFallback?: string }

export class HostState {
  readonly cache = new HostCache()
  readonly zipCache = new BlockCache(512 * 1024 * 1024)
  /** Builds block XML: inline by default; the io-host installs its worker_threads pool. */
  constructor(public render: BlockRenderer = inlineRenderer(toFileFormula), public diagnostics: () => Pick<HostSaveResult, 'xmlWorkers' | 'xmlWorkerJobs' | 'xmlFallback'> = () => ({ xmlWorkers: 0, xmlWorkerJobs: 0 })) {}
}

/** Build the package's zip chunks (no file IO). */
export async function buildHostZip(req: HostSaveRequest, state: HostState): Promise<{ chunks: Uint8Array[]; bytes: number; blocks: number; reused: number; notice?: string }> {
  const scope = `${req.namespace ?? 'local'}:${req.docId}`
  const attempt = async (reuse: boolean) => {
    let blocks = 0, reused = 0
    const warnings: SheetLongStrings[] = []
    const parts: PackagePart[] = await Promise.all(req.parts.map(async p => {
      if (!p.hostSheet) return { name: p.name, data: p.data, store: p.store }
      const hs = req.hostSheets.find(h => h.sheetId === p.hostSheet)
      if (!hs) throw new Error(`Missing host sheet ${p.hostSheet}`)
      const refs = (req.blocks[hs.sheetId] ?? []).map(b => isRef(b) ? { ...b, ref: `${scope}:${b.ref}` } : { ...b, key: `${scope}:${b.key}` })
      const sheet = await assembleSheet({ ...hs, sheetId: `${scope}:${hs.sheetId}` }, refs, state.cache, state.render, key => (reuse ? state.zipCache.peekKey(key) : undefined))
      blocks += sheet.stats.blocks
      reused += sheet.stats.reused
      if (sheet.longStringCount) warnings.push({ sheet: hs.sheetName ?? hs.path, count: sheet.longStringCount, cells: sheet.longStrings })
      return { name: p.name, data: sheet.chunks, chunkKeys: sheet.keys }
    }))
    const zip = await buildZip(parts, { level: req.level ?? 6, cache: state.zipCache })
    return { ...zip, blocks, reused, notice: longStringNotice(warnings) }
  }
  try {
    return await attempt(true)
  } catch (error) {
    // A compressed chunk we planned to reuse was evicted meanwhile: rebuild its XML.
    if (error instanceof MissingChunkError) return attempt(false)
    throw error
  }
}

export async function runHostSave(req: HostSaveRequest, state: HostState): Promise<HostSaveResult> {
  const t0 = performance.now()
  const hits = state.zipCache.hits, misses = state.zipCache.misses
  preflightZipMetadata(req.parts.map(p => ({ name: p.name, stored: p.store, size: (Array.isArray(p.data) ? p.data : [p.data]).reduce((n, b) => n + b.length, 0) })))
  const scope = `${req.namespace ?? 'local'}:${req.docId}`
  for (let attempt = 0; attempt < 2; attempt++) {
    let blocks = 0, reused = 0, bytes = 0
    const warnings: SheetLongStrings[] = [], hash = createHash('sha256')
    async function* parts(): AsyncGenerator<ZipPart> {
      for (const p of req.parts) {
        if (!p.hostSheet) { yield { name: p.name, data: p.data, store: p.store }; continue }
        const hs = req.hostSheets.find(h => h.sheetId === p.hostSheet)
        if (!hs) throw new Error(`Missing host sheet ${p.hostSheet}`)
        const refs = (req.blocks[hs.sheetId] ?? []).map(b => isRef(b) ? { ...b, ref: `${scope}:${b.ref}` } : { ...b, key: `${scope}:${b.key}` })
        const sheet = await streamSheet({ ...hs, sheetId: `${scope}:${hs.sheetId}` }, refs, state.cache, state.render, key => attempt === 0 ? state.zipCache.peekKey(key) : undefined)
        blocks += sheet.stats.blocks; reused += sheet.stats.reused
        yield { name: p.name, data: sheet.chunks }
        if (sheet.longStringCount) warnings.push({ sheet: hs.sheetName ?? hs.path, count: sheet.longStringCount, cells: sheet.longStrings })
      }
    }
    async function* output(): AsyncGenerator<Uint8Array> {
      const zip = streamZip(parts(), { level: req.level ?? 6, cache: state.zipCache })
      for await (const chunk of req.encrypt === undefined ? zip : encryptPackage(zip, req.encrypt)) {
        bytes += chunk.length; hash.update(chunk); yield chunk
      }
    }
    try {
      await atomicWrite(req.path, output())
      return { bytes, ms: performance.now() - t0, blocks, reusedBlocks: reused, cacheHits: state.zipCache.hits - hits, cacheMisses: state.zipCache.misses - misses, sha256: hash.digest('hex'), notice: longStringNotice(warnings), ...state.diagnostics() }
    } catch (error) {
      // atomicWrite wraps stream failures with a save message. Preserve typed cache failures
      // for the producer's resend protocol, after the failed temp has been closed/removed.
      let cause: unknown = error
      while (cause instanceof Error) {
        if (cause instanceof MissingBlocksError) throw cause
        if (cause instanceof MissingChunkError) { if (attempt === 0) break; throw cause }
        cause = cause.cause
      }
      if (!(cause instanceof MissingChunkError) || attempt) throw error
    }
  }
  throw new Error('Background save could not rebuild its compressed cache')
}
