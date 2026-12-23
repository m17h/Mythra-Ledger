/**
 * Messages between main and the io-host utility process, and validation of renderer requests.
 * Every field coming from the renderer is checked: names are zip part names, data are bytes,
 * blocks are typed arrays of consistent lengths, keys are short ASCII. The renderer never
 * chooses the destination: main resolves and approves the path, then forwards.
 */
import type { HostSaveRequest, HostSaveResult } from './hostCore'
import { validPackageParts } from '../packageValidation'
import type { BlockRef } from '../../../core/io/save/assemble'
import type { EncodedBlock } from '../../../core/io/save/blocks'
import type { HostSheet } from '../../../core/io/xlsx'

export type MainToHost =
  | { type: 'save'; id: number; request: HostSaveRequest }
  | { type: 'drop'; docId: string }
  /** A direct renderer port (transferred with the message) for window `windowId`. */
  | { type: 'port'; windowId: number }
  /** Main approved one save of `windowId` to `path`; the renderer presents `token`. */
  | { type: 'approve'; token: string; path: string; windowId: number }
export type HostToMain =
  | { type: 'ready' }
  | { type: 'saved'; id: number; result: HostSaveResult }
  | { type: 'failed'; id: number; message: string; missing?: string[] }
  /**
   * A direct-port save started / ended (main waits for these on quit, records recents, and
   * finalises AutoRecover snapshots), or was refused ('denied': no start/end follows). `token`
   * is the approval the save presented.
   */
  | PortSaveEvent

export interface PortSaveEvent { type: 'portSave'; phase: 'start' | 'end' | 'denied'; token?: string; path?: string; ok?: boolean; message?: string; sha256?: string; notice?: string }

/** Renderer -> io-host over the direct port. */
export interface PortSaveMessage { type: 'save'; id: number; token: string; request: RendererSaveRequest }
/** io-host -> renderer over the direct port. */
export type PortReply =
  | { type: 'saved'; id: number; path: string; result: HostSaveResult }
  | { type: 'failed'; id: number; code: 'missing' | 'failed' | 'denied'; message: string }

/** What the renderer sends (path is approved separately by main). */
export interface RendererSaveRequest {
  docId: string
  parts: HostSaveRequest['parts']
  hostSheets: HostSheet[]
  blocks: Record<string, BlockRef[]>
}

const KEY = /^[A-Za-z0-9_:.\-|]{1,200}$/
const fail = (what: string): never => { throw new Error(`Invalid save request: ${what}`) }
const isInt = (v: unknown, max = 2 ** 31) => typeof v === 'number' && Number.isInteger(v) && v >= 0 && v < max

function validBlock(b: unknown): BlockRef {
  const o = b as Record<string, unknown>
  if (!o || typeof o !== 'object') fail('block')
  if (typeof o.ref === 'string') {
    if (!KEY.test(o.ref) || !isInt(o.block, 1 << 20)) fail('block ref')
    return { ref: o.ref, block: o.block as number }
  }
  const n = o.n
  if (!isInt(n, 1 << 24) || typeof o.key !== 'string' || !KEY.test(o.key) || !isInt(o.block, 1 << 20)) fail('block header')
  const typed: [string, new (...a: never[]) => ArrayBufferView, number | 'any'][] = [
    ['rows', Int32Array, n as number], ['cols', Int32Array, n as number], ['vkind', Uint8Array, n as number], ['num', Float64Array, n as number],
    ['style', Int32Array, n as number], ['flags', Uint8Array, n as number], ['str', Int32Array, n as number], ['fml', Int32Array, n as number],
    ['arr', Int32Array, n as number], ['text', Uint8Array, 'any'], ['offs', Int32Array, 'any']
  ]
  for (const [name, type, len] of typed) {
    const v = o[name]
    if (!(v instanceof type) || (len !== 'any' && (v as unknown as { length: number }).length !== len)) fail(`block.${name}`)
  }
  const offs = o.offs as Int32Array, strings = offs.length - 1
  if (strings < 0) fail('block.offs')
  for (const name of ['str', 'fml', 'arr']) for (const i of o[name] as Int32Array) if (i < -1 || i >= strings) fail(`block.${name} index`)
  const rows = o.rows as Int32Array, cols = o.cols as Int32Array
  for (let i = 0; i < rows.length; i++) if (rows[i] < 0 || rows[i] >= 1048576 || cols[i] < 0 || cols[i] >= 16384 || Math.floor(rows[i] / 4096) !== o.block) fail('block cell address')
  return o as unknown as EncodedBlock
}

function validHostSheet(h: unknown): HostSheet {
  const o = h as Record<string, unknown>
  if (!o || typeof o !== 'object' || typeof o.sheetId !== 'string' || o.sheetId.length > 200 || typeof o.path !== 'string' || typeof o.head !== 'string' || typeof o.tail !== 'string') fail('host sheet')
  if (o.sheetName !== undefined && (typeof o.sheetName !== 'string' || o.sheetName.length > 200)) fail('host sheet name')
  if (!Array.isArray(o.xf) || !o.xf.every(e => Array.isArray(e) && isInt(e[0]) && isInt(e[1]))) fail('host sheet xf')
  if (!Array.isArray(o.nativeRows) || !o.nativeRows.every(e => Array.isArray(e) && isInt(e[0], 1048577) && e[1] && typeof e[1].attrs === 'string')) fail('host sheet rows')
  if (!Array.isArray(o.dynamic) || !o.dynamic.every(a => typeof a === 'string' && /^[A-Z]{1,3}\d{1,7}$/.test(a))) fail('host sheet dynamic')
  if (!o.dynamicRanges || typeof o.dynamicRanges !== 'object' || !Object.values(o.dynamicRanges).every(v => v === undefined || (typeof v === 'string' && /^[A-Z]{1,3}\d{1,7}(:[A-Z]{1,3}\d{1,7})?$/.test(v)))) fail('host sheet dynamic ranges')
  if (o.rich !== undefined) {
    const r = o.rich as { texts?: unknown; styles?: unknown } | null
    if (!r || !Array.isArray(r.texts) || !Array.isArray(r.styles)) fail('host sheet rich text')
    if (!(r!.texts as unknown[]).every(t => Array.isArray(t) && t.length === 4 && typeof t[0] === 'string' && isInt(t[1]) && typeof t[2] === 'string' && typeof t[3] === 'string')) fail('host sheet rich text')
    if (!(r!.styles as unknown[]).every(s => Array.isArray(s) && s.length === 3 && isInt(s[0]) && isInt(s[1]) && typeof s[2] === 'string')) fail('host sheet rich styles')
  }
  return o as unknown as HostSheet
}

export function validRendererSave(raw: unknown): RendererSaveRequest {
  const o = raw as Record<string, unknown>
  if (!o || typeof o !== 'object' || typeof o.docId !== 'string' || !/^[A-Za-z0-9]{1,64}$/.test(o.docId)) fail('docId')
  const parts = validPackageParts(o.parts, true)
  if (!Array.isArray(o.hostSheets) || o.hostSheets.length > 1000) fail('hostSheets')
  const hostSheets = (o.hostSheets as unknown[]).map(validHostSheet)
  const names = new Set(parts.map(p => p.name))
  for (const h of hostSheets) if (!names.has(h.path)) fail('host sheet path')
  for (const p of parts) if (p.hostSheet && !hostSheets.some(h => h.sheetId === p.hostSheet)) fail('host part')
  const blocks: Record<string, BlockRef[]> = {}
  if (!o.blocks || typeof o.blocks !== 'object') fail('blocks')
  for (const [sheetId, list] of Object.entries(o.blocks as Record<string, unknown>)) {
    if (!hostSheets.some(h => h.sheetId === sheetId) || !Array.isArray(list) || list.length > 1 << 16) fail('blocks list')
    blocks[sheetId] = (list as unknown[]).map(validBlock)
  }
  return { docId: o.docId as string, parts, hostSheets, blocks }
}
