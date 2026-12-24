/**
 * Hostable command modules for UI code. Same functions and signatures as `@core/commands` & co.
 *
 * With an ordinary Workbook (flag off) every call goes straight to the real function. With the
 * DocumentHost's view replica the call is PROBED: the real function runs against the replica
 * until it reaches its first mutation (the replica throws PROBE from `transact` / a mutation
 * method). Then nothing has changed yet, and the whole call is recorded and runs on the host
 * against the authoritative workbook. Read-only calls (no mutation) simply return their result.
 * Nested hostable calls inside a probe run inline, so the OUTERMOST call is the one recorded.
 */
import * as commands from '@core/commands'
import * as fillModule from '@core/commands/fill'
import * as printModule from '@core/commands/print'
import * as findModule from '@core/commands/findReplace'
import * as objectsModule from '@core/commands/objects'
import * as chartsModule from '@core/commands/charts'
import * as sparklinesModule from '@core/commands/sparklines'
import * as filterModule from '../filter/logic'
import { Workbook } from '@core/model/workbook'
import { listening, report, tapped } from './tap'
import { PROBE, ViewWorkbook } from './viewWorkbook'

type AnyFn = (...args: unknown[]) => unknown

/**
 * Commands known to mutate, whose preflight reads document-sized data (sorting keys, fill sources,
 * whole bands): recorded for the host straight away instead of being probed on the replica, which
 * would run that preflight on this thread (and against partial data). Their validation runs on the
 * host; an error comes back through the batch's error reply.
 */
export const RECORD_DIRECT: Record<string, ReadonlySet<string>> = {
  cmd: new Set(['sortRange', 'sortList', 'fixErrors', 'advancedFilter', 'insertRows', 'deleteRows', 'insertCols', 'deleteCols', 'moveLines', 'moveRange', 'insertCells', 'deleteCells', 'placeOverCells', 'pasteRange', 'clearRange', 'formatRange', 'setBorders', 'mergeCells', 'unmergeCells', 'setRangeInputs', 'insertCheckboxes', 'toggleCheckboxes', 'deleteContents', 'insertSlicers', 'connectSlicer', 'connectPivot', 'pickSlicer', 'addCustomView', 'applyCustomView', 'setBookWindows']),
  fill: new Set(['autoFill', 'fillDown', 'fillRight'])
}

function wrap(mod: string, name: string, fn: AnyFn): AnyFn {
  const direct = RECORD_DIRECT[mod]?.has(name) ?? false
  return function (this: unknown, ...args: unknown[]) {
    const wb = args[0]
    if (!(wb instanceof ViewWorkbook)) return listening() && wb instanceof Workbook ? tapped([mod, name, ...args.slice(1)], () => fn.apply(this, args)) : fn.apply(this, args)
    if (wb.probing > 0) return fn.apply(this, args)
    if (direct) return wb.recordCall(mod, name, args.slice(1))
    wb.probing++
    let probing = true
    try {
      return fn.apply(this, args)
    } catch (e) {
      if (e !== PROBE) throw e
      wb.probing--
      probing = false
      return wb.recordCall(mod, name, args.slice(1))
    } finally {
      if (probing) wb.probing--
    }
  }
}

/** Wrap every function export of a module (classes and constants pass through). */
export function hostable<M extends object>(mod: string, m: M): M {
  const out: Record<string, unknown> = {}
  for (const [k, v] of Object.entries(m)) {
    const isClass = typeof v === 'function' && /^class[\s{]/.test(Function.prototype.toString.call(v))
    out[k] = typeof v === 'function' && !isClass ? wrap(mod, k, v as AnyFn) : v
  }
  return out as M
}

export const cmd = hostable('cmd', commands)
const setSheetView = cmd.setSheetView
/** In a second window on the document: that window's own (ViewWorkbook.ownViews). */
Object.assign(cmd, { setSheetView: (wb: Parameters<typeof setSheetView>[0], sheetId: string, patch: Partial<commands.SheetViewProps>) => {
  if (!(wb instanceof ViewWorkbook && wb.ownViews)) return setSheetView(wb, sheetId, patch)
  const done = report([['cmd', 'setSheetView', sheetId, patch]])
  wb.setOwnView(sheetId, commands.viewPatch(patch))
  done(true)
} })
const setBookWindows = cmd.setBookWindows
/** No ChangeSet brings this back from the host (it is no change of the document): noted here as well. */
Object.assign(cmd, { setBookWindows: (wb: Parameters<typeof setBookWindows>[0], windows: Parameters<typeof setBookWindows>[1]) => { if (wb instanceof ViewWorkbook) wb.setWindows(windows); setBookWindows(wb, windows) } })
export const fillCmd = hostable('fill', fillModule)
export const printCmd = hostable('print', printModule)
export const findCmd = hostable('findReplace', findModule)
export const objectsCmd = hostable('objects', objectsModule)
export const chartsCmd = hostable('charts', chartsModule)
export const sparklinesCmd = hostable('sparklines', sparklinesModule)
export const filterCmd = hostable('filter', filterModule)
