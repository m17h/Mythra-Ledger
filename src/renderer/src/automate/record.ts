/**
 * The recorder (Automate > Record Action): listens where every change passes (host/tap.ts), keeps
 * what the user does as steps, and what has no step as a note. Undo takes back what was recorded
 * for it. References are relative or absolute as in Excel: while relative, they move with the
 * active cell when the action runs; what the user does to the first selection is always "the selection".
 */
import { create } from 'zustand'
import { ACTION_LIMITS, describeStep, mapRefs, parseAction, shiftArg, type ActionStep, type SavedAction } from '@core/actions'
import { formatAddress, formatRange, parseSheetRange } from '@core/model/address'
import type { PrintSettings } from '@core/model/types'
import type { Sheet } from '@core/model/sheet'
import { useDoc } from '../state/doc'
import { paneCtls } from '../grid/controller'
import { hostFor } from '../host/current'
import { docQuery } from '../host/route'
import { listen, unlisten, type TappedCall } from '../host/tap'
import { isPrint, known, printChange, translate, type Draft, type Facts, type Translated } from './translate'

export interface Slot {
  id: number
  /** What was done in one go is taken back in one go. */
  gesture: number
  steps: ActionStep[]
  cannot?: string
  /** How a sheet is shown: no undo step, so Undo does not take it back. */
  free?: true
}
interface Recording {
  on: boolean
  relative: boolean
  slots: Slot[]
  /** Steps so far (for the ribbon and the limit). */
  count: number
}
export const useRecorder = create<Recording>(() => ({ on: false, relative: false, slots: [], count: 0 }))
export const setRelative = (relative: boolean): void => useRecorder.setState({ relative })

interface Session {
  home: string
  anchor: { row: number; col: number }
  start: string
  untouched: boolean
  /** The user chose a cell while references were absolute: what follows is relative to a fixed place. */
  lost: boolean
  made: Map<string, string>
  counts: Map<string, number>
  undone: Slot[][]
  pending: Set<Promise<void>>
  off: () => void
}
let session: Session | null = null
let ids = 1, gesture = 0, inGesture = false

const place = () => { const s = useDoc.getState(); return JSON.stringify([s.activeSheetId, s.selection.active, s.selection.ranges]) }
const put = (slots: Slot[]): void => useRecorder.setState({ slots, count: slots.reduce((n, s) => n + s.steps.length, 0) })
const change = (id: number, fn: (s: Slot) => Slot | null): void => put(useRecorder.getState().slots.flatMap((s) => (s.id === id ? fn(s) ?? [] : [s])))

const names = (s: Session, kind: string): string => { const n = (s.counts.get(kind) ?? 0) + 1; s.counts.set(kind, n); return `${kind} ${n}` }

/** What the (upper left) grid shows first. */
function first(sheetId: string): { row: number; col: number } | undefined {
  const vp = sheetId === useDoc.getState().activeSheetId ? paneCtls.get('tl')?.viewport() : undefined
  return !vp ? undefined : { row: vp.geom.rows.indexAt(vp.geom.rows.offset(vp.geom.frozenRows) + vp.scrollY), col: vp.geom.cols.indexAt(vp.geom.cols.offset(vp.geom.frozenCols) + vp.scrollX) }
}
function facts(s: Session): Facts {
  const doc = useDoc.getState(), wb = doc.workbook
  return {
    wb, sheetId: doc.activeSheetId, selection: doc.selection, untouched: s.untouched,
    sheet: (id) => (id === s.home ? '' : s.made.get(id) ?? wb.getSheet(id)?.name ?? ''), made: (id) => s.made.get(id), first, query: <T,>(name: string, arg?: unknown) => docQuery<T>(name, arg)
  }
}

/** References that name a fixed place stay there, unless the recording is relative to the active cell. */
function placed(d: Draft, absolute: boolean): ActionStep {
  let explicit = false, open = false
  mapRefs(d.tool, d.args, (v, kind, axis) => {
    if (kind === 'formula' || kind === 'typed' || kind === 'either') return v
    if (typeof v === 'string' && /^\{(selection|cell)\}$/.test(v)) open = true
    else { let moved: unknown = null; try { moved = shiftArg(v, kind, axis, 1, 1) } catch { /* at the edge */ } if (moved !== v) explicit = true }
    return v
  })
  return { tool: d.tool, args: d.args, ...(absolute && (explicit || !open) ? { fixed: true as const } : {}) }
}
/** Why the tools would refuse a step; checked now, so that nothing recorded turns out useless later. */
function problem(step: ActionStep, made: Iterable<string>): string | null {
  let text = JSON.stringify(step.args)
  for (const m of made) text = text.replaceAll(m.slice(0, -1) + ' sheet}', 'x').replaceAll(m, 'x')
  try { parseAction({ name: 'x', steps: [{ tool: step.tool, args: JSON.parse(text) as Record<string, unknown> }] }); return null } catch (e) { return (e instanceof Error ? e.message : String(e)).replace(/^Step 1[^:]*: /, '') }
}

function heard(s: Session, call: TappedCall, label: string): (ok: boolean, result?: unknown, changed?: boolean) => void {
  const id = ids++, f = facts(s), absolute = !useRecorder.getState().relative || s.lost
  if (!inGesture) { inGesture = true; gesture++; setTimeout(() => { inGesture = false }, 0) }
  const before = new Set(f.wb.sheets.map((x: Sheet) => x.id)), full = useRecorder.getState().count >= ACTION_LIMITS.steps
  const print = isPrint(call) ? { sheetId: call[2] as string, was: structuredClone(f.wb.getSheet(call[2] as string)?.props.print) as PrintSettings | undefined } : null
  let settle!: (keep: boolean) => void
  const kept = new Promise<boolean>((r) => { settle = r })
  // Nothing to show yet, and a view that reads while it renders must not make another one render: nobody is told.
  const state = useRecorder.getState()
  state.slots = [...state.slots, { id, gesture, steps: [], ...(call[0] === 'cmd' && call[1] === 'setSheetView' ? { free: true as const } : {}) }]
  if (!state.slots.at(-1)!.free) s.undone = []
  const own = print ? Promise.resolve(null as Translated) : translate(call, f, label).then((t) => t, () => label || call[1])
  const claim = (d: Draft, oid: string) => { if (!s.made.has(oid)) { const name = names(s, d.makes!.name); s.made.set(oid, `{${name}}`) } }
  // An id that is known before is good for calls that follow at once.
  const early = own.then((t) => { if (Array.isArray(t)) for (const d of t) if (d.makes?.id) claim(d, d.makes.id); return t })
  const work = Promise.all([early, kept]).then(([t, keep]) => {
    if (!keep) return change(id, () => null)
    if (print) {
      const now = f.wb.getSheet(print.sheetId), data = now && printChange(print.was, now.props.print)
      t = data ? [{ tool: 'page_setup', args: { ...(f.sheet(print.sheetId) ? { sheet: f.sheet(print.sheetId) } : {}), action: 'set', data } }] : null
    }
    if (t === null || (Array.isArray(t) && !t.length)) return change(id, () => null)
    if (full && Array.isArray(t)) t = `anything after ${ACTION_LIMITS.steps} steps`
    if (typeof t === 'string') { const cannot = t; return change(id, (x) => ({ ...x, cannot })) }
    const steps = t.map((d) => placed(d, absolute))
    for (const step of steps) { const why = problem(step, s.made.values()); if (why) return change(id, (x) => ({ ...x, cannot: `${describeStep(step).toLowerCase()} (${why})` })) }
    t.forEach((d, i) => { const oid = d.makes && idOf(d, Array.isArray(results) ? results[i] : results, before, s); if (oid) { claim(d, oid); steps[i].as = s.made.get(oid)!.slice(1, -1) } })
    change(id, (x) => ({ ...x, steps }))
  }).finally(() => s.pending.delete(work))
  let results: unknown
  s.pending.add(work)
  return (ok, result, changed) => { results = result; settle(ok && (changed !== false || known(call))) }
}
/** The id of what a step made: known before, answered, or found as the sheet that is new. */
function idOf(d: Draft, result: unknown, before: ReadonlySet<string>, s: Session): string | undefined {
  const r = result as { activeSheetId?: string; value?: unknown; id?: string; pivot?: { id: string } } | string | undefined
  const fresh = useDoc.getState().workbook.sheets.find((x) => !before.has(x.id) && !s.made.has(x.id))?.id
  if (d.makes!.kind === 'sheet') return fresh ?? (typeof r === 'object' ? r?.activeSheetId ?? r?.id : undefined)
  const oid = d.makes!.id ?? (typeof r === 'string' ? r : typeof r?.value === 'string' ? r.value : r?.pivot?.id ?? r?.id)
  // The sheet a PivotTable or a chart was given: "{PivotTable 1 sheet}".
  if (oid && fresh && d.makes!.kind !== 'table') { if (!s.made.has(oid)) s.made.set(oid, `{${names(s, d.makes!.name)}}`); s.made.set(fresh, `${s.made.get(oid)!.slice(0, -1)} sheet}`) }
  return oid
}

export function startRecording(): void {
  if (session) return
  const doc = useDoc.getState(), wb = doc.workbook
  const s: Session = { home: doc.activeSheetId, anchor: { ...doc.selection.active }, start: place(), untouched: true, lost: false, made: new Map(), counts: new Map(), undone: [], pending: new Set(), off: () => {} }
  s.off = useDoc.subscribe((now, was) => {
    // Another document: what was recorded belongs to the one that is gone.
    if (now.workbook !== wb) return dropRecording()
    if (now.selection === was.selection && now.activeSheetId === was.activeSheetId) return
    if (s.untouched && place() === s.start) return
    s.untouched = false
    if (!useRecorder.getState().relative) s.lost = true
  })
  session = s
  useRecorder.setState({ on: true, slots: [], count: 0 })
  listen({
    calls: (calls, label) => { const all = calls.map((c) => heard(s, c, label)); return (ok, result, changed) => { for (const d of all) d(ok, result, changed) } },
    undo: () => {
      const { slots } = useRecorder.getState(), last = slots.findLast((x) => !x.free)?.gesture, taken = (x: Slot) => x.gesture === last && !x.free
      if (last === undefined) return put([{ id: ids++, gesture: ++gesture, steps: [], cannot: 'undoing what was done before the recording' }])
      s.undone.push(slots.filter(taken))
      put(slots.filter((x) => !taken(x)))
    },
    redo: () => { const back = s.undone.pop(); if (back) put([...useRecorder.getState().slots, ...back]) }
  }, wb, !hostFor(wb))
}

export interface Recorded { steps: ActionStep[]; anchor?: string; cannot: string[] }
/** Stop, and what was recorded. */
export async function stopRecording(): Promise<Recorded | null> {
  const s = session
  if (!s) return null
  s.off(); unlisten(); session = null
  useRecorder.setState({ on: false })
  while (s.pending.size) await Promise.all(s.pending)
  const { slots } = useRecorder.getState()
  const steps = slots.flatMap((x) => x.steps), doc = useDoc.getState()
  put([])
  const last = doc.workbook.getSheet(doc.activeSheetId)
  if (steps.length && place() !== s.start && last && !last.props.chartSheet) {
    const sheet = doc.activeSheetId === s.home ? '' : s.made.get(doc.activeSheetId) ?? last.name
    steps.push({ tool: 'select_range', args: { ...(sheet ? { sheet } : {}), range: formatRange(doc.selection.ranges.at(-1) ?? { start: doc.selection.active, end: doc.selection.active }) }, ...(!useRecorder.getState().relative || s.lost ? { fixed: true as const } : {}) })
  }
  const tidy = joined(steps), text = JSON.stringify(tidy.map((x) => x.args))
  for (const x of tidy) if (x.as && !text.includes(`{${x.as}}`) && !text.includes(`{${x.as} sheet}`)) delete x.as
  return { steps: tidy.slice(0, ACTION_LIMITS.steps), ...(tidy.some((x) => !x.fixed) ? { anchor: formatAddress(s.anchor) } : {}), cannot: [...new Set(slots.flatMap((x) => (x.cannot ? [x.cannot] : [])))] }
}
/** Stop without keeping anything. */
export function dropRecording(): void {
  session?.off()
  session = null
  unlisten()
  useRecorder.setState({ on: false, slots: [], count: 0 })
}

/** Cells typed one after the other, below or beside each other, are one step. */
function joined(steps: ActionStep[]): ActionStep[] {
  const out: ActionStep[] = []
  for (const step of steps) {
    const last = out.at(-1), a = last && block(last), b = block(step)
    if (a && b && last.args.sheet === step.args.sheet && !!last.fixed === !!step.fixed && a.values.length * a.w + b.values.length * b.w <= 10_000) {
      const below = b.r.start.col === a.r.start.col && b.w === a.w && b.r.start.row === a.r.end.row + 1, beside = b.r.start.row === a.r.start.row && b.values.length === a.values.length && b.r.start.col === a.r.end.col + 1
      if (below || beside) {
        out[out.length - 1] = { ...last, args: { ...last.args, range: formatRange({ start: a.r.start, end: b.r.end }), values: below ? [...a.values, ...b.values] : a.values.map((row, i) => [...row, ...b.values[i]]) } }
        continue
      }
    }
    out.push(step)
  }
  return out
}
function block(s: ActionStep) {
  if (s.tool !== 'write_range' || typeof s.args.range !== 'string') return null
  const r = parseSheetRange(s.args.range)?.range, values = s.args.values as unknown[][]
  return r ? { r, values, w: values[0].length } : null
}

/** Steps Claude just did, as an action (Claude panel > Save as Action). */
export const stepsOfAction = (steps: ActionStep[], name: string): SavedAction => parseAction({ name, steps })
