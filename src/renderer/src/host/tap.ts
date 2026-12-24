/**
 * Where the recorder of saved actions listens (automate/record.ts). Every change the user makes goes
 * through one of two doors: with the DocumentHost on through its client, with the flag off through
 * the wrapped commands (host/cmd.ts), docCall / docOp (host/route.ts) and the mutation methods of the
 * workbook. All of them report here, in the same notation: [module, name, ...arguments], with the
 * module "op" for a document operation and "tool" for a tool of Claude. Nobody listens normally.
 */
import type { Workbook } from '@core/model/workbook'
import { WB_METHODS } from './modules'

export type TappedCall = readonly [mod: string, name: string, ...args: unknown[]]
/** Told before the call runs; the answer is told how it went: `result` as far as it is known, `changed` false when it only read. */
export type Done = (ok: boolean, result?: unknown, changed?: boolean) => void
export interface Tap {
  calls(calls: readonly TappedCall[], label: string): Done
  undo(): void
  redo(): void
}

let tap: Tap | null = null
/** Calls in progress on this thread: what they do inside is part of them. */
let depth = 0
/** Work that nobody is told about. */
let quiet = 0
let unhook: (() => void) | null = null
/** Whether something was reported since the last commit (flag off). */
let told = false
/** Whether a call in progress changed the workbook (flag off). */
let touched = false

export const listening = (): boolean => tap !== null && depth === 0
/** Work that belongs to what was reported already, or to another window: nobody is told. */
export function quietly<T>(run: () => T): T {
  depth++; quiet++
  try { return run() } finally { depth--; quiet-- }
}

export function report(calls: readonly TappedCall[], label = ''): Done {
  if (!tap || depth) return () => {}
  told = true
  return tap.calls(calls, label)
}
export const reportUndo = (kind: 'undo' | 'redo'): void => { if (!depth) tap?.[kind]() }

/** Run a call on this thread and report it (flag off). */
export function tapped<T>(call: TappedCall, run: () => T): T {
  const was = { told, touched }, done = report([call])
  touched = false
  depth++
  try {
    const r = run()
    if (!touched) told = was.told
    done(true, r, touched)
    return r
  } catch (e) {
    done(false)
    throw e
  } finally {
    depth--
    touched ||= was.touched
  }
}

/** Start listening. `local`: the workbook itself is on this thread (flag off). */
export function listen(t: Tap, wb: Workbook, local: boolean): void {
  unlisten()
  tap = t
  told = false
  if (!local) return
  const own = wb as unknown as Record<string, unknown>, proto = Object.getPrototypeOf(wb) as Record<string, (...a: unknown[]) => unknown>
  for (const m of WB_METHODS) own[m] = function (this: Workbook, ...a: unknown[]) { touched = true; return listening() ? tapped(['wb', m, ...a], () => proto[m].apply(this, a)) : proto[m].apply(this, a) }
  for (const m of ['undo', 'redo'] as const) own[m] = function (this: Workbook) { if (listening()) reportUndo(m); told = true; return proto[m].apply(this) }
  // Whatever changed the workbook without being reported is said, never left out silently.
  const off = wb.on((cs) => {
    if (quiet || cs.trial) return
    if (cs.origin !== 'system') touched = true
    if (!told && cs.origin === 'user' && tap) tap.calls([['wb', 'commit']], cs.label ?? '')(true)
    told = false
  })
  unhook = () => { off(); for (const m of [...WB_METHODS, 'undo', 'redo']) delete own[m] }
}
export function unlisten(): void {
  tap = null
  unhook?.()
  unhook = null
}
