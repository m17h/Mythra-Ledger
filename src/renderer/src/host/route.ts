/**
 * Routing helpers for UI code that needs a RESULT computed from the whole document. With the flag
 * off they run locally and synchronously (so behaviour and tests are unchanged); on the
 * DocumentHost they run there and resolve asynchronously.
 */
import type { Workbook } from '@core/model/workbook'
import type { RangeAddress } from '@core/model/address'
import { useDoc } from '../state/doc'
import { hostFor } from './current'
import { DOC_OPS, DOC_QUERIES, type OpContext, type OpResult } from './docOps'
import { listening, tapped } from './tap'
import { encodeArg } from './modules'
import { unwrapSettled } from './client'

export type Maybe<T> = T | Promise<T>

/** A pending value (an in-process host's already-settled replies don't count: they resolve now). */
export const isPromise = <T>(v: Maybe<T>): v is Promise<T> => !!v && typeof (v as Promise<T>).then === 'function' && !unwrapSettled(v)

/** Unwrap an in-process host's settled reply synchronously (throws its error). */
export function resolveNow<T>(v: Maybe<T>): Maybe<T> {
  const s = unwrapSettled(v)
  if (!s) return v
  if (!s.ok) throw s.v
  return s.v as T
}

/** Continue with a value that may or may not be a promise (sync stays sync). */
export function after<T, U>(v: Maybe<T>, fn: (t: T) => U): Maybe<U> {
  const now = resolveNow(v)
  return isPromise(now) ? now.then(fn) : fn(now)
}

function context() {
  const s = useDoc.getState()
  const sheet = s.workbook.getSheet(s.activeSheetId) ?? s.workbook.sheets[0]
  return { wb: s.workbook, sheet, sheetId: sheet.id, selection: s.selection }
}

/** A named read-only query (DOC_QUERIES) against the current document. */
export function docQuery<T>(name: string, arg?: unknown): Maybe<T> {
  const c = context()
  const host = hostFor(c.wb)
  if (host) return resolveNow(host.query<T>(name, arg, { sheetId: c.sheetId, selection: c.selection }))
  return DOC_QUERIES[name](c, arg) as T
}

/** Run a document op on this thread (flag off). */
export function runOp(name: string, c: OpContext, arg: unknown): OpResult | void {
  if (!DOC_OPS[name].readOnly) c.wb.endTrial()
  const run = () => DOC_OPS[name].run(c, arg)
  return listening() ? tapped(['op', name, arg], run) : run()
}

/** A named document op (DOC_OPS) against the current document. */
export function docOp(name: string, arg?: unknown): Maybe<OpResult> {
  const c = context()
  const host = hostFor(c.wb)
  if (host) return resolveNow(host.op(name, arg, { sheetId: c.sheetId, selection: c.selection }))
  return runOp(name, c, arg) ?? {}
}

/**
 * Call a hostable function `fn(wb, ...args)` and get its result: locally (flag off) or on the host
 * (module/name from host/modules.ts). `read` calls must not mutate.
 */
export function docCall<T>(wb: Workbook, mod: string, name: string, fn: (wb: Workbook, ...a: never[]) => T, args: unknown[], read = false): Maybe<T> {
  const host = hostFor(wb)
  if (!host) {
    if (!read) wb.endTrial()
    const run = () => (fn as (wb: Workbook, ...a: unknown[]) => T)(wb, ...args)
    return !read && listening() ? tapped([mod, name, ...args], run) : run()
  }
  const s = useDoc.getState()
  return resolveNow(host.call<T>(mod, name, args.map(encodeArg), read, { sheetId: s.activeSheetId, selection: s.selection }))
}

/**
 * Run synchronous code that reads `ranges` of a sheet (chart layout, print pages, previews) with
 * those cells hydrated into the replica first; local and synchronous with the flag off.
 */
export function withRanges<T>(wb: Workbook, sheetId: string, ranges: RangeAddress[], fn: () => T): Maybe<T> {
  const host = hostFor(wb)
  if (!host || host.fullMirror || !ranges.length) return fn()
  return Promise.all(ranges.map((r) => host.hydrate(sheetId, r))).then((releases) => {
    try {
      // Never decide from a partial copy: a range too large to bring over is an error, not blanks.
      if (releases.some((r) => !r.complete)) throw new Error('This range is too large to read at once while the document runs in a background thread. Try a smaller range.')
      return fn()
    } finally {
      for (const r of releases) r()
    }
  })
}
