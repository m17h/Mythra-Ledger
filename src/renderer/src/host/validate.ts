/**
 * Runtime validation of requests arriving at the DocumentHost (hardening). Messages cross a thread
 * boundary as structured clones, so TypeScript types guarantee nothing at runtime: every request
 * is checked for its type, required fields and their types, and size bounds before HostCore acts
 * on it. A bad request is rejected with an error reply; nothing is half-applied.
 */
import type { HostRequest } from './protocol'

export const LIMITS = {
  /** Identifiers, names, labels, tokens. */
  short: 4096,
  /** Free text (a journal to replay, a long label). */
  text: 512 * 1024 * 1024,
  /** Bytes of a file to open. */
  bytes: 2 ** 31 - 1,
  rects: 16,
  tileKeys: 8192,
  evict: 65_536,
  /** Recorded calls in one batch (a UI transaction recording many mutations). */
  calls: 5_000_000,
  callArgs: 64,
  selectionRanges: 10_000,
  cancelSlots: 4096
} as const

const TYPES = new Set(['load', 'cancelLoad', 'journal', 'viewport', 'tiles', 'batch', 'op', 'undo', 'redo', 'query', 'tool', 'cancelFlags', 'save', 'ioPort', 'saveToIo', 'saveDone', 'recoverySnapshot', 'ping', 'region', 'adopt', 'call', 'openView', 'closeView', 'attach'])

class BadRequest extends Error {
  constructor(what: string) {
    super(`Invalid request to the document host: ${what}`)
  }
}

const isObj = (v: unknown): v is Record<string, unknown> => typeof v === 'object' && v !== null && !Array.isArray(v)
const int = (v: unknown): v is number => typeof v === 'number' && Number.isSafeInteger(v)
const str = (v: unknown, max: number = LIMITS.short): v is string => typeof v === 'string' && v.length <= max
const optStr = (v: unknown, max: number = LIMITS.short) => v === undefined || str(v, max)
const optBool = (v: unknown) => v === undefined || typeof v === 'boolean'

function need(ok: boolean, what: string): void {
  if (!ok) throw new BadRequest(what)
}

function cell(v: unknown): boolean {
  return isObj(v) && int(v.row) && int(v.col) && v.row >= 0 && v.col >= 0
}
function range(v: unknown): boolean {
  return isObj(v) && cell(v.start) && cell(v.end)
}

function regionOk(v: unknown): void {
  need(isObj(v) && isObj(v.currency), 'region')
  const r = v as Record<string, unknown>, c = r.currency as Record<string, unknown>
  need(['tag', 'decimal', 'thousands', 'list', 'arrayColumn', 'dateSep', 'timeSep', 'shortDate', 'longDate', 'longTime'].every((k) => str(r[k], 200) && r[k] !== '') && ['am', 'pm'].every((k) => str(r[k], 100)) && typeof r.indian === 'boolean' && ['mdy', 'dmy', 'ymd'].includes(r.order as string) && int(r.firstDay), 'region')
  need(str(c.symbol, 100) && typeof c.before === 'boolean' && typeof c.space === 'boolean' && int(c.digits) && (c.digits as number) >= 0 && (c.digits as number) <= 9, 'region currency')
  need((['months', 'monthsShort', 'days', 'daysShort'] as const).every((k) => { const l = r[k]; return Array.isArray(l) && l.length === (k[0] === 'm' ? 12 : 7) && l.every((x) => str(x, 100)) }), 'region names')
}

function context(r: Record<string, unknown>): void {
  need(str(r.sheetId), 'sheetId')
  const s = r.selection
  need(isObj(s) && cell(s.active) && Array.isArray(s.ranges) && s.ranges.length <= LIMITS.selectionRanges && s.ranges.every(range), 'selection')
}

/** Throws BadRequest unless `req` is a well-formed, bounded HostRequest. */
export function validateRequest(req: unknown, opts: { inProcess: boolean }): asserts req is HostRequest {
  need(isObj(req) && typeof req.type === 'string' && TYPES.has(req.type), 'unknown request type')
  const r = req as Record<string, unknown>
  if ('epoch' in r) need(int(r.epoch) && (r.epoch as number) >= 0, 'epoch')
  if ('cmdId' in r) need(int(r.cmdId), 'cmdId')
  switch (r.type) {
    case 'region': return regionOk(r.region)
    case 'load':
      need(r.kind === 'new' || r.kind === 'xlsx' || r.kind === 'csv', 'load kind')
      need(r.bytes === undefined || (r.bytes instanceof Uint8Array && r.bytes.byteLength <= LIMITS.bytes), 'load bytes')
      need(optStr(r.name) && optStr(r.delimiter, 8) && optStr(r.sheetName) && optStr(r.sheetId) && optStr(r.journal, LIMITS.text), 'load fields')
      break
    case 'journal':
      need(r.action === 'enable' || r.action === 'disable' || r.action === 'reset', 'journal action')
      break
    case 'viewport':
      need(str(r.sheetId) && Array.isArray(r.rects) && r.rects.length <= LIMITS.rects, 'viewport')
      for (const x of r.rects as unknown[]) need(isObj(x) && int(x.tr0) && int(x.tr1) && int(x.tc0) && int(x.tc1), 'viewport rect')
      break
    case 'tiles':
      need(str(r.sheetId) && Array.isArray(r.keys) && r.keys.length <= LIMITS.tileKeys, 'tiles')
      for (const k of r.keys as unknown[]) need(Array.isArray(k) && k.length === 2 && int(k[0]) && int(k[1]) && k[0] >= 0 && k[1] >= 0, 'tile key')
      need(r.evict === undefined || (Array.isArray(r.evict) && r.evict.length <= LIMITS.evict && r.evict.every((e) => str(e))), 'evict')
      break
    case 'batch':
      context(r)
      need(str(r.label, LIMITS.short) && typeof r.origin === 'string' && (r.history === 'normal' || r.history === 'none'), 'batch fields')
      need(Array.isArray(r.calls) && r.calls.length <= LIMITS.calls, 'batch calls')
      for (const c of r.calls as unknown[]) need(Array.isArray(c) && c.length >= 2 && c.length <= LIMITS.callArgs + 2 && str(c[0]) && str(c[1]), 'recorded call')
      break
    case 'op':
    case 'query':
      context(r)
      need(str(r.name), 'name')
      break
    case 'tool':
      context(r)
      need(str(r.tool) && typeof r.dirty === 'boolean' && optStr(r.requestId), 'tool fields')
      need(r.deadline === undefined || (typeof r.deadline === 'number' && Number.isFinite(r.deadline)), 'tool deadline')
      need(r.cancelSlot === undefined || (int(r.cancelSlot) && r.cancelSlot >= 0 && r.cancelSlot < LIMITS.cancelSlots), 'tool cancel slot')
      break
    case 'call':
      context(r)
      need(str(r.mod) && str(r.name) && typeof r.read === 'boolean' && Array.isArray(r.args) && r.args.length <= LIMITS.callArgs, 'call fields')
      break
    case 'cancelFlags':
      need(r.flags instanceof Int32Array && r.flags.length <= LIMITS.cancelSlots && typeof SharedArrayBuffer !== 'undefined' && r.flags.buffer instanceof SharedArrayBuffer, 'cancel flags')
      break
    case 'save':
    case 'saveToIo':
      need(optBool(r.journalReset), 'journalReset')
      need(r.format === undefined || r.format === 'xlsx' || r.format === 'xlsm', 'format')
      if (r.type === 'saveToIo') need(str(r.token), 'token')
      break
    case 'saveDone':
      need(int(r.jobId) && typeof r.commit === 'boolean' && optBool(r.invalidate), 'saveDone')
      break
    case 'ioPort':
      need(r.port === null || (isObj(r.port) && typeof (r.port as { postMessage?: unknown }).postMessage === 'function'), 'port')
      break
    case 'openView':
    case 'closeView':
      need(int(r.id), 'window')
      if (r.type === 'openView') need(isObj(r.port) && typeof (r.port as { postMessage?: unknown }).postMessage === 'function', 'port')
      break
    case 'adopt':
      // Hands over a live Workbook object: only meaningful (and allowed) in-process.
      need(opts.inProcess, 'adopt is only available in-process')
      break
  }
}
