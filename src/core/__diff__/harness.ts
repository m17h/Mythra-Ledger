/**
 * Differential harness: run an op sequence against the frozen reference core and the live core in
 * lockstep, compare full snapshots after every step, and shrink failures to a minimal repro.
 *
 *   const res = runLockstep(ops)          // { ok: true, ambiguous, knownBug? } | { ok: false, step, diffs }
 *
 * The reference is order-dependent (its results depend on JS Map insertion order of sheet.cells), so
 * before every op its cell Maps are canonicalised to row-major order, and a second reference side
 * kept in reverse order flags order-ambiguous steps, where either reference result is accepted. Known
 * reference bugs (knownReferenceBugs.ts) are accepted only when an entry explains every difference.
 *   expectSameBehaviour(ops)              // throws with a readable report (use in repro tests)
 *   shrink(ops) / formatRepro(ops, ...)   // minimal failing sequence as a ready-to-paste test
 */
import { LIVE, REF, type Impl } from './impl'
import { applyOp, newSide, type Side } from './apply'
import { cloneWorkbook } from './resync'
import { diffEntries, diffSnapshots, formatDiff, snapshot, type DiffEntry, type Snapshot } from './snapshot'
import { afterPos, beforePos, cellOf, cellTrusted, circularCells, downstreamOf, KNOWN_LIVE_LIMITATIONS, KNOWN_REFERENCE_BUGS, staleBoxCoversContent, type KnownBugContext, type KnownReferenceBug } from './knownReferenceBugs'
import { Provenance } from './provenance'
import type { Op } from './ops'

export interface Mismatch {
  ok: false
  incomplete?: undefined
  /** Index of the first op after which the two cores disagree (-1 = initial state). */
  step: number
  diffs: string[]
}
export interface Pass {
  ok: true
  /** Steps where the reference disagreed with itself under a different cell order (either result accepted). */
  ambiguous: number[]
  /** Steps whose differences a KNOWN_REFERENCE_BUGS entry fully explained. */
  knownBugs: { id: string; step: number }[]
  /** Steps after which all sides were rebuilt from the live state (see resync below). */
  resyncs: number[]
  /** Ops whose result was compared (every op, for a Pass). */
  compared: number
}
/**
 * The sequence could not be checked to its end: it needed one more resync than maxResyncs allows.
 * Not a pass (`ok` is false) and not a mismatch; the suite counts these against a share guard.
 */
export interface Incomplete {
  ok: false
  incomplete: true
  /**
   * Why (incompleteReason): "resyncs" (the budget ran out), or for an op on excused data the kind
   * of difference that stopped it: "history", "outcome", "console", "formula", "style", "pivot",
   * "props", "value", "other". The suite budgets each reason separately.
   */
  reason: string
  /** The step whose (excusable) differences would have needed the extra resync. */
  step: number
  diffs: string[]
  ambiguous: number[]
  knownBugs: { id: string; step: number }[]
  resyncs: number[]
  /** Ops before `step` (those compared). */
  compared: number
}
export type LockstepResult = Pass | Mismatch | Incomplete

/** A real mismatch (not a pass, not an incomplete sequence). */
export const isMismatch = (r: LockstepResult): r is Mismatch => !r.ok && !r.incomplete

const ID_IN_TEXT = /\b[a-z]+_[0-9a-z]{9,}\b/g

/** Run `fn` with console.error/warn captured (the engine logs and swallows onChange failures). */
function captured<T>(fn: () => T): { result: T; logs: string[] } {
  const logs: string[] = []
  const err = console.error, warn = console.warn
  console.error = (...a: unknown[]) => void logs.push('error: ' + a.map((x) => (x instanceof Error ? x.message : String(x))).join(' '))
  console.warn = (...a: unknown[]) => void logs.push('warn: ' + a.map((x) => (x instanceof Error ? x.message : String(x))).join(' '))
  try {
    return { result: fn(), logs }
  } finally {
    console.error = err
    console.warn = warn
  }
}

function step(side: Side, op: Op): { outcome: string; logs: string[] } {
  const { result, logs } = captured(() => applyOp(side, op))
  return { outcome: result.replace(ID_IN_TEXT, '#id'), logs: logs.map((l) => l.replace(ID_IN_TEXT, '#id')) }
}

export interface LockstepOptions {
  /** Compare snapshots only every N steps (and always after the last). Default 1. */
  every?: number
  /** The two implementations to compare (default [REF, LIVE]); [REF, REF] checks harness determinism. */
  sides?: [Impl, Impl]
  /**
   * Run a second reference side whose cells are kept in a different canonical order, and accept
   * either reference result where the two disagree (v1 output depends on Map insertion order).
   * Default true.
   */
  ambiguity?: boolean
  /** Resyncs allowed per sequence before it is reported as diverged (default 8). */
  maxResyncs?: number
  /**
   * Re-derivation (default true): when the remaining differences are all cell values / spills, rebuild
   * the reference from its own state with the cells a known bug explains set to live's values, and
   * accept the rest if the reference's own engine then agrees with live (see rederive()).
   */
  rederive?: boolean
  /** Allowlist of reference bugs (default KNOWN_REFERENCE_BUGS; pass [] to see raw differences). */
  knownBugs?: KnownReferenceBug[]
  /**
   * Known live limitations, checked before the reference-bug entries (default
   * KNOWN_LIVE_LIMITATIONS, or [] when knownBugs is [] — raw differences).
   */
  liveLimitations?: KnownReferenceBug[]
}

export type CellOrder = 'rowMajor' | 'reverse'

/**
 * Rebuild every sheet's cell Map so it iterates in a canonical order (same entries, same objects).
 * The v1 engine's results depend on Map insertion order (used-extent clipping, spill conflicts);
 * the rewrite iterates in logical row-major order, so the reference is canonicalised to match.
 */
export function canonicaliseCellOrder(wb: Side['wb'], order: CellOrder): void {
  for (const sheet of wb.sheets) {
    const cells = sheet.cells as unknown as Map<number, unknown>
    if (!(cells instanceof Map) || cells.size < 2) continue
    const keys = [...cells.keys()]
    let sorted = true
    for (let i = 1; i < keys.length && sorted; i++) sorted = order === 'rowMajor' ? keys[i - 1] < keys[i] : keys[i - 1] > keys[i]
    if (sorted) continue
    const entries = [...cells.entries()].sort((x, y) => (order === 'rowMajor' ? x[0] - y[0] : y[0] - x[0]))
    cells.clear()
    for (const [k, v] of entries) cells.set(k, v)
  }
}

export function runLockstep(ops: Op[], opts: LockstepOptions = {}): LockstepResult {
  const every = Math.max(1, opts.every ?? 1)
  const [implA, implB] = opts.sides ?? [REF, LIVE]
  const liveLimits = opts.liveLimitations ?? (opts.knownBugs && !opts.knownBugs.length ? [] : KNOWN_LIVE_LIMITATIONS)
  // Live limitations first: no v1-bug class may absorb them.
  const knownBugs = [...liveLimits, ...(opts.knownBugs ?? KNOWN_REFERENCE_BUGS)]
  const maxResyncs = opts.maxResyncs ?? 8
  const useAlt = (opts.ambiguity ?? true) && implA.name === 'ref'
  const { result: sides } = captured(() => [newSide(implA), newSide(implB), useAlt ? newSide(implA) : null] as const)
  let [ref, live, alt] = sides as unknown as [Side, Side, Side | null]
  const canon = (side: Side, order: CellOrder) => side.impl.name === 'ref' && canonicaliseCellOrder(side.wb, order)
  const ambiguous: number[] = []
  const hits: { id: string; step: number }[] = []
  const resyncs: number[] = []
  const prov = new Provenance()
  prov.rebase(live.wb, live.wb)
  const first = diffSnapshots(snapshot(ref.wb), snapshot(live.wb))
  if (first.length) return { ok: false, step: -1, diffs: first }

  /** The reference's / live's state before the current step (reused from the previous comparison). */
  let refBefore: Snapshot | null = null
  let lastRef: Snapshot | null = null
  let liveBefore: Snapshot | null = null
  let lastLive: Snapshot | null = null
  /** Live's incremental state at the step that triggered a resync (for the comparison right after it). */
  let liveIncremental: Snapshot | null = null
  /**
   * The last successful row / column insert / delete while it is the newest history entry (undone:
   * an undo has reversed it, so a redo re-applies it). Gives an undo / redo step its band edit
   * (KnownBugContext.bandOp).
   */
  let band: { op: Op; undone: boolean } | null = null
  /** The band edit of the current step (the op, or what the undo / redo of `band` applies). */
  let bandOp: Op | undefined
  /**
   * A resync held back by one op (v1-arrayRange-not-moved-by-band-edits): the step that needs it,
   * and live's rebuild checked at that step. Done before the next op unless that op is the undo /
   * redo of the band edit, which is compared against v1's own undo / redo first.
   */
  let deferred: { i: number; op: Op; freshLive: Side['wb']; inc: Snapshot } | null = null

  interface Comparison {
    /** Differences nothing explained (empty = the step passed). */
    rest: DiffEntry[]
    amb: boolean
    /** Cells excused at this step: explained by an entry (or re-derived), or accepted by order ambiguity. */
    excused: Set<string>
    /** The entry that excused each explained cell. */
    by: Map<string, string>
    ctx: KnownBugContext | null
  }
  /** Cells explained at the previous comparison, with the entry that explained them. */
  let prevBy = new Map<string, string>()
  /**
   * Continuity: a value difference on a cell an entry excused at the previous comparison, unchanged
   * since then in both cores (same formula, same value) — nothing at this step re-triggers the
   * entry, the excused difference simply persists — is excused again when live still holds the
   * corrected result (cellTrusted). Returns the entry id, or null.
   */
  const persists = (ctx: KnownBugContext, d: DiffEntry): string | null => {
    const c = cellOf(d, ctx)
    if (!c || !ctx.refBefore || !ctx.liveBefore) return null
    const sheet = Number(c.slice(0, c.indexOf('!'))), key = c.slice(c.indexOf('!') + 1)
    const m = /^([A-Z]+)(\d+)$/.exec(key)!
    const at = beforePos(ctx.op, ctx.ref.sheets.length, sheet, Number(m[2]) - 1, [...m[1]].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1)
    if (!at) return null
    let prior = ''
    for (let x = at[1] + 1; x > 0; x = Math.floor((x - 1) / 26)) prior = String.fromCharCode(65 + ((x - 1) % 26)) + prior
    prior += at[0] + 1
    const id = prevBy.get(`${sheet}!${prior}`)
    if (!id) return null
    const same = (now: Snapshot, was: Snapshot) => {
      const x = now.sheets[sheet]?.cells[key] as { v?: unknown; f?: string; sp?: unknown } | undefined
      const y = was.sheets[sheet]?.cells[prior] as { v?: unknown; f?: string; sp?: unknown } | undefined
      return JSON.stringify(x?.v ?? null) === JSON.stringify(y?.v ?? null) && x?.f === y?.f && !x?.sp === !y?.sp
    }
    return same(ctx.ref, ctx.refBefore) && same(ctx.live, ctx.liveBefore) && cellTrusted(ctx, c) ? id : null
  }
  /** Compare the three sides' states after step i. */
  const compareState = (i: number, op: Op, afterResync = false): Comparison => {
    const sr = snapshot(ref.wb), sl = snapshot(live.wb)
    lastRef = sr
    lastLive = sl
    let entries = diffEntries(sr, sl).filter((d) => !sameDisplayedStyle(d, sr, sl))
    let amb = false
    const excused = new Set<string>()
    if (entries.length && alt) {
      // A difference is accepted when live matches the reference under the other cell order.
      const altDiffs = diffEntries(snapshot(alt.wb), sl)
      // pathsOverlap(x, d) for some alt x, through Sets (thousands of differences on long runs):
      // equal paths, d a prefix of x, or x a prefix of d, cut at a '.' / '[' boundary
      const altPaths = new Set<string>()
      const altPrefixes = new Set<string>()
      for (const x of altDiffs) {
        altPaths.add(x.path)
        for (let i = 1; i < x.path.length; i++) if (x.path[i] === '.' || x.path[i] === '[') altPrefixes.add(x.path.slice(0, i))
      }
      const overlapsAlt = (p: string) => {
        if (altPaths.has(p) || altPrefixes.has(p)) return true
        for (let i = 1; i < p.length; i++) if ((p[i] === '.' || p[i] === '[') && altPaths.has(p.slice(0, i))) return true
        return false
      }
      const kept = entries.filter((d) => overlapsAlt(d.path))
      if (kept.length < entries.length) amb = true
      const keptSet = new Set(kept)
      for (const d of entries) {
        if (keptSet.has(d)) continue
        const c = cellOf(d, { ref: sr, live: sl }) ?? cellIdOf(d.path)
        if (c) excused.add(c)
      }
      entries = kept
    }
    const by = new Map<string, string>()
    if (!entries.length) return { rest: [], amb, excused, by, ctx: null }
    const injected = new Set([...prov.cells(live.wb), ...excused])
    const ctx: KnownBugContext = {
      op, diffs: entries, ref: sr, live: sl, refWb: ref.wb, liveWb: live.wb, liveCircular: circularCells(live.wb), injected,
      ...(refBefore ? { refBefore } : {}), ...(liveBefore ? { liveBefore } : {}),
      ...(afterResync ? { afterResync, ...(liveIncremental ? { liveIncremental } : {}) } : {}),
      ...(bandOp && !afterResync ? { bandOp } : {})
    }
    const rest: DiffEntry[] = []
    const used = new Set<string>()
    for (const d of entries) {
      const id = knownBugs.find((b) => b.explains(ctx, d))?.id ?? (knownBugs.length ? persists(ctx, d) : null)
      if (!id) {
        rest.push(d)
        continue
      }
      used.add(id)
      const c = cellOf(d, ctx) ?? cellIdOf(d.path)
      if (c) {
        excused.add(c)
        by.set(c, id)
      }
    }
    if (!rest.length) {
      for (const id of used) hits.push({ id, step: i })
      return { rest, amb, excused, by, ctx }
    }
    const derived = knownBugs.length && opts.rederive !== false ? rederive(ctx, knownBugs) : null
    if (derived) {
      for (const id of derived) hits.push({ id, step: i })
      for (const d of entries) {
        const c = cellOf(d, ctx)!
        excused.add(c)
        if (!by.has(c)) by.set(c, CASCADE_ID)
      }
      return { rest: [], amb, excused, by, ctx }
    }
    return { rest, amb, excused, by, ctx }
  }

  /**
   * Rebuild every side from live's state (`freshLive`: live's own rebuild, already checked against
   * its incremental state `inc`) and compare again: anything unexplained now is a real difference.
   */
  const resyncNow = (i: number, op: Op, freshLive: Side['wb'], inc: Snapshot): Mismatch | null => {
    resyncs.push(i)
    const src = live.wb
    const { result: fresh } = captured(() => [cloneWorkbook(src, implA), alt ? cloneWorkbook(src, implA) : null] as const)
    ref = { impl: implA, wb: fresh[0] }
    live = { impl: implB, wb: freshLive }
    alt = fresh[1] ? { impl: implA, wb: fresh[1] } : null
    prov.rebase(src, freshLive)
    // Rebuilt sides start with an empty history.
    band = null
    // Freshly rebuilt from identical data: any unexplained difference now is a real one.
    liveIncremental = inc
    const again = compareState(i, op, true)
    liveIncremental = null
    prov.setExcused(again.excused)
    prevBy = again.by
    return again.rest.length ? { ok: false, step: i, diffs: ['(after resync from the live state)', ...again.rest.slice(0, 12).map(formatDiff)] } : null
  }
  /** The band edit an op applies: an insert / delete itself, or what the undo / redo of `band` applies. */
  const bandOf = (op: Op): Op | undefined =>
    op.k === 'ins' || op.k === 'del' ? op : op.k === 'undo' && band && !band.undone ? inverseBand(band.op) : op.k === 'redo' && band?.undone ? band.op : undefined

  for (let i = 0; i < ops.length; i++) {
    const op = ops[i]
    bandOp = bandOf(op)
    if (deferred) {
      // The held-back resync: the undo / redo of the band edit is compared against v1's own undo /
      // redo first (a held-back resync is then decided by that step); any other op resyncs first.
      const d = deferred
      deferred = null
      if (!(bandOp && (op.k === 'undo' || op.k === 'redo'))) {
        if (resyncs.length >= maxResyncs) return { ok: false, incomplete: true, reason: 'resyncs', step: d.i, diffs: ['(array range divergence)'], ambiguous, knownBugs: hits, resyncs, compared: d.i }
        const bad = resyncNow(d.i, d.op, d.freshLive, d.inc)
        if (bad) return bad
        bandOp = bandOf(op)
      }
    }
    refBefore = lastRef ?? snapshot(ref.wb)
    liveBefore = lastLive ?? snapshot(live.wb)
    lastRef = lastLive = null
    let a: ReturnType<typeof step>, b: ReturnType<typeof step>, c: ReturnType<typeof step> | null = null
    try {
      canon(ref, 'rowMajor')
      a = step(ref, op)
      if (alt) {
        canon(alt, 'reverse')
        c = step(alt, op)
      }
    } catch (e) {
      // applyOp catches command errors; anything escaping it is a harness problem in the reference.
      throw new Error(`reference core crashed on step ${i}: ${String(e)}`)
    }
    const next = prov.predict(op, live.wb)
    // The op reads / writes a range holding excused data (an excused cell or a pasted copy of one).
    const touched = prov.touches(op, live.wb)
    // Where such an op makes the cores differ in something that is never excused (history, outcome,
    // formula text, styles), the rest of the sequence cannot be checked: incomplete, not a pass.
    const stop = (diffs: string[]): LockstepResult =>
      touched ? { ok: false, incomplete: true, reason: incompleteReason(diffs), step: i, diffs: ['(op on excused data: differences that are never excused)', ...diffs.slice(0, 6)], ambiguous, knownBugs: hits, resyncs, compared: i } : { ok: false, step: i, diffs }
    const sheetsBefore = live.wb.sheets.map((s) => s.id)
    const historyBefore = historyKey(live.wb)
    try {
      // (canon is a no-op for the live core: its storage is free to iterate however it likes.)
      canon(live, 'rowMajor')
      b = step(live, op)
    } catch (e) {
      return { ok: false, step: i, diffs: [`live crashed: ${e instanceof Error ? e.stack : String(e)}`] }
    }
    prov.commit(op, live.wb, b.outcome === 'ok' ? next : null, sheetsBefore)
    // Track the newest band edit for a later undo / redo (a refused op leaves the history alone).
    if (b.outcome === 'ok' && op.k !== 'recalc') {
      if (op.k === 'ins' || op.k === 'del') band = { op, undone: false }
      else if (op.k === 'undo' && band && !band.undone) band.undone = true
      else if (op.k === 'redo' && band?.undone) band.undone = false
      // Only a new history entry (or another undo / redo) buries it: a no-op (a fill of empty
      // cells, an undo with nothing to undo) leaves the history, and the band edit's place in it, alone.
      else if (historyKey(live.wb) !== historyBefore) band = null
    }
    // Outcome, console output and (below) formula text, literal inputs and history are never excused
    // or resynced away: only an order-ambiguous reference accepts a difference there.
    const diffs: string[] = []
    let amb = false
    if (a.outcome !== b.outcome) {
      if (c && c.outcome === b.outcome) amb = true
      else diffs.push(`outcome: ref=${JSON.stringify(a.outcome)} live=${JSON.stringify(b.outcome)}`)
    }
    // Console output must match message by message (ids normalised), not just in count.
    const sameLogs = (x: string[], y: string[]) => x.length === y.length && x.every((l, k) => l === y[k])
    if (!sameLogs(a.logs, b.logs)) {
      if (c && sameLogs(c.logs, b.logs)) amb = true
      else diffs.push(`console: ref=${JSON.stringify(a.logs.slice(0, 2))} live=${JSON.stringify(b.logs.slice(0, 2))}`)
    }
    // The one excusable outcome difference (lead-approved): live refuses to change part of a CSE
    // array as Excel does, v1 lets the op through. Live's state must be exactly unchanged; every
    // side is then rebuilt from live's state.
    // The same refusal of a sort that would move a whole CSE array's rows (also Excel's rule) is
    // the second one (v1-allows-sorting-over-cse-array).
    let cseRefused = false
    if (knownBugs.length && diffs.length === 1 && a.outcome === 'ok' && b.outcome === CSE_REFUSAL && liveBefore) {
      const after = snapshot(live.wb)
      const id = !cseRefusalBlocker(op, liveBefore, after) ? CSE_CLASS_ID : !sortOverCseBlocker(op, liveBefore, after, live.wb) ? CSE_SORT_CLASS_ID : null
      if (id) {
        cseRefused = true
        diffs.length = 0
        hits.push({ id, step: i })
      }
    }
    if (diffs.length) return stop(diffs)
    if (!cseRefused && !(i % every === every - 1 || i === ops.length - 1)) {
      if (amb) ambiguous.push(i)
      continue
    }
    const r: Comparison = cseRefused ? { rest: [], amb: false, excused: new Set(), by: new Map(), ctx: null } : compareState(i, op)
    if (amb || r.amb) ambiguous.push(i)
    prov.setExcused(r.excused)
    prevBy = r.by
    // The line-style class leaves the cores' style representation and undo history permanently
    // apart (v1 has no explicit default and records no undo step), which no later step could be
    // compared through: rebuild every side from live's state right after it (resync.ts maps the
    // explicit default to a v1 stand-in).
    const staleBand = !r.rest.length && hits.some((h) => h.step === i && h.id === BAND_CLASS_ID)
    // A stale v1 box over live content (a literal v1 overwrote): v1's undo cannot restore it, resync now.
    const proactive = cseRefused || (!r.rest.length && hits.some((h) => h.step === i && STYLE_DIVERGENCE_IDS.has(h.id))) || (staleBand && !!r.ctx && staleBoxCoversContent(r.ctx))
    // v1 kept an array range where it was (v1-arrayRange-not-moved-by-band-edits): the cores' array
    // ranges stay apart until v1's own undo puts the cells back under them. Live's state is checked
    // against its own rebuild now; the resync is held back by one op (see `deferred`).
    if (!proactive && staleBand) {
      const { result: freshLive } = captured(() => cloneWorkbook(live.wb, implB))
      const inc = lastLive ?? snapshot(live.wb)
      const drift = incrementalDrift(op, inc, snapshot(freshLive), liveBefore, live.wb, freshLive)
      if (drift.length) return { ok: false, step: i, diffs: ['(live incremental state differs from its own rebuild)', ...drift] }
      deferred = { i, op, freshLive, inc }
      continue
    }
    if (!r.rest.length && !proactive) continue
    const lines = r.rest.slice(0, 12).map(formatDiff)
    // Unexplained differences. A resync (rebuild every side from live's state) is allowed only when
    // EVERY one of them descends from an excused cell: a value / spill difference on a literal cell
    // carrying excused provenance (a pasted copy of an excused value), or downstream of such a cell
    // or of a cell excused at this step, with live holding the corrected result there (cellTrusted).
    const why = proactive ? null : resyncBlocker(r, prov.cells(live.wb))
    if (why) return stop([...lines, ...(why === true ? [] : [why])])
    // Live's incremental state must equal its own rebuild from the same data (only the spill
    // conflicts Excel resolves incrementally, where the existing spill keeps its cells, may differ).
    const { result: freshLive } = captured(() => cloneWorkbook(live.wb, implB))
    const inc = lastLive ?? snapshot(live.wb)
    const drift = incrementalDrift(op, inc, snapshot(freshLive), liveBefore, live.wb, freshLive)
    if (drift.length) return { ok: false, step: i, diffs: ['(live incremental state differs from its own rebuild)', ...drift] }
    if (resyncs.length >= maxResyncs) return { ok: false, incomplete: true, reason: 'resyncs', step: i, diffs: proactive ? ['(line-style divergence)'] : lines.slice(0, 6), ambiguous, knownBugs: hits, resyncs, compared: i }
    const bad = resyncNow(i, op, freshLive, inc)
    if (bad) return bad
  }
  return { ok: true, ambiguous, knownBugs: hits, resyncs, compared: ops.length }
}

const CSE_REFUSAL = "err: You can't change part of an array."
export const CSE_CLASS_ID = 'v1-allows-changing-part-of-cse-array'
export const CSE_SORT_CLASS_ID = 'v1-allows-sorting-over-cse-array'
export const BAND_CLASS_ID = 'v1-arrayRange-not-moved-by-band-edits'

/** A workbook's undo / redo state, to tell whether an op added (or popped) a history entry. */
const historyKey = (wb: Side['wb']) => `${wb.canUndo}|${wb.canRedo}|${wb.undoLabel ?? ''}|${wb.redoLabel ?? ''}`

/** What undoing a row / column insert / delete applies: the opposite edit of the same lines. */
function inverseBand(op: Op): Op {
  return op.k === 'ins' ? { ...op, k: 'del' } : op.k === 'del' ? { ...op, k: 'ins' } : op
}

type ArrayBox = { start: { row: number; col: number }; end: { row: number; col: number } }

/**
 * Why a refusal of a sort is NOT the excusable v1-allows-sorting-over-cse-array (reason), or null:
 * live's state, history included, is exactly what it was before the step; every CSE array the sort
 * range meets lies wholly inside it (a partial overlap is v1-allows-changing-part-of-cse-array's);
 * at least one of them has several cells; and the sort WOULD move one of those arrays' rows. The
 * last is decided independently of live: v1 sorts a copy of live's (unchanged) state in which the
 * first cell of every row of those arrays carries a unique font tag, and a tag leaving its row means
 * the sort moves that array's rows (styles move with the rows and never decide the order).
 */
export function sortOverCseBlocker(op: Op, before: Snapshot, after: Snapshot, liveWb: Side['wb']): string | null {
  if (op.k !== 'sort') return 'not a sort'
  if (diffEntries(before, after).length) return 'live changed although it refused the sort'
  const n = before.sheets.length
  const at = ((op.s % n) + n) % n
  // With a header row only the body below it is sorted (and checked against arrays).
  const r1 = Math.max(0, Math.min(op.a[0], op.a[2])) + (op.header ? 1 : 0), c1 = Math.max(0, Math.min(op.a[1], op.a[3]))
  const r2 = Math.max(0, op.a[0], op.a[2]), c2 = Math.max(0, op.a[1], op.a[3])
  const arrays = new Map<string, ArrayBox>()
  for (const raw of Object.values(before.sheets[at]?.cells ?? {})) {
    const ar = (raw as { ar?: ArrayBox }).ar
    if (!ar || ar.end.row < r1 || ar.start.row > r2 || ar.end.col < c1 || ar.start.col > c2) continue
    if (ar.start.row < r1 || ar.end.row > r2 || ar.start.col < c1 || ar.end.col > c2) return 'an array only partly inside the sort range'
    if (ar.end.row > ar.start.row || ar.end.col > ar.start.col) arrays.set(JSON.stringify(ar), ar)
  }
  if (!arrays.size) return 'no multi-cell CSE array inside the sort range'
  const { result: moved } = captured(() => {
    const side: Side = { impl: REF, wb: cloneWorkbook(liveWb, REF) }
    const sheet = side.wb.sheets[at]
    const tag = (r: number) => `__diff_row_${r}`
    for (const ar of arrays.values())
      for (let r = ar.start.row; r <= ar.end.row; r++) REF.cmd.formatRange(side.wb, sheet.id, { start: { row: r, col: ar.start.col }, end: { row: r, col: ar.start.col } }, { font: { name: tag(r) } })
    if (applyOp(side, op) !== 'ok') return null
    const fontAt = (r: number, c: number) => {
      const id = sheet.getCell(r, c)?.styleId
      return id ? side.wb.styles.get(id)?.font?.name : undefined
    }
    return [...arrays.values()].some((ar) => {
      for (let r = ar.start.row; r <= ar.end.row; r++) if (fontAt(r, ar.start.col) !== tag(r)) return true
      return false
    })
  })
  if (moved === null) return 'v1 does not sort the range either'
  return moved ? null : "the sort would not move a CSE array's rows"
}

/**
 * Why a refusal to change part of a CSE array is NOT the excusable v1 difference (reason), or null:
 * the op's target must partially overlap a live CSE array range (before the step), and live's
 * state, history included, must be exactly what it was before the step.
 */
export function cseRefusalBlocker(op: Op, before: Snapshot, after: Snapshot): string | null {
  if (diffEntries(before, after).length) return 'live changed although it refused the op'
  if (!('s' in op)) return 'not a range op'
  const n = before.sheets.length
  const sh = (x: number) => ((x % n) + n) % n
  /** A target box; `skip`: a part of it the op does not change (a fill's source). */
  type B = { sheet: number; r1: number; c1: number; r2: number; c2: number; skip?: B }
  const box = (sheet: number, a: [number, number, number, number]): B => ({ sheet, r1: Math.max(0, Math.min(a[0], a[2])), c1: Math.max(0, Math.min(a[1], a[3])), r2: Math.max(0, a[0], a[2]), c2: Math.max(0, a[1], a[3]) })
  const targets: B[] = []
  const at = sh(op.s)
  switch (op.k) {
    case 'set': targets.push({ sheet: at, r1: op.r, c1: op.c, r2: op.r, c2: op.c }); break
    case 'clear': case 'unmerge': targets.push(box(at, op.a)); break
    case 'sort': {
      // With a header row only the body below it changes.
      const b = box(at, op.a)
      targets.push(op.header ? { ...b, r1: b.r1 + 1 } : b)
      break
    }
    case 'merge': {
      // A merge clears its box but the top-left cell (which keeps its content).
      const b = box(at, op.a)
      targets.push({ ...b, skip: { ...b, r2: b.r1, c2: b.c1 } })
      break
    }
    case 'fill': {
      // Fill down / right writes the box but its first row / column (the source); a single row /
      // column is filled from the line above / to the left, so all of it changes.
      const b = box(at, op.a)
      const single = op.dir === 'down' ? b.r1 === b.r2 : b.c1 === b.c2
      targets.push(single ? b : { ...b, skip: op.dir === 'down' ? { ...b, r2: b.r1 } : { ...b, c2: b.c1 } })
      break
    }
    case 'autofill': {
      // Extending writes the target but the source; shrinking clears the source but the target.
      const src = box(at, op.src), tgt = box(at, op.tgt)
      const inside = (x: B, y: B) => x.r1 >= y.r1 && x.r2 <= y.r2 && x.c1 >= y.c1 && x.c2 <= y.c2
      targets.push(inside(src, tgt) ? { ...tgt, skip: src } : inside(tgt, src) ? { ...src, skip: tgt } : tgt)
      break
    }
    case 'move': {
      const b = box(at, op.a)
      targets.push(b, { sheet: op.ts < 0 ? at : sh(op.ts), r1: op.r, c1: op.c, r2: op.r + b.r2 - b.r1, c2: op.c + b.c2 - b.c1 })
      break
    }
    case 'copy': {
      const b = box(at, op.a), d = box(op.ts < 0 ? at : sh(op.ts), op.d)
      const [h, w] = op.transpose ? [b.c2 - b.c1 + 1, b.r2 - b.r1 + 1] : [b.r2 - b.r1 + 1, b.c2 - b.c1 + 1]
      // The pasted area: the destination tiled when it is a multiple of the clip, else one clip.
      const dh = d.r2 - d.r1 + 1, dw = d.c2 - d.c1 + 1
      targets.push({ ...d, r2: d.r1 + (dh % h === 0 ? dh : h) - 1, c2: d.c1 + (dw % w === 0 ? dw : w) - 1 })
      break
    }
    case 'ins': case 'del': {
      const lo = op.at, hi = op.k === 'del' ? op.at + op.n - 1 : op.at
      targets.push(op.axis === 'row' ? { sheet: at, r1: lo, c1: 0, r2: hi, c2: 16_383 } : { sheet: at, r1: 0, c1: lo, r2: 1_048_575, c2: hi })
      break
    }
    default: return 'not a range op'
  }
  for (const [i, s] of before.sheets.entries()) {
    for (const raw of Object.values(s.cells)) {
      const ar = (raw as { ar?: { start: { row: number; col: number }; end: { row: number; col: number } } }).ar
      if (!ar) continue
      for (const t of targets) {
        if (t.sheet !== i) continue
        let meets = t.r1 <= ar.end.row && ar.start.row <= t.r2 && t.c1 <= ar.end.col && ar.start.col <= t.c2
        let covers = t.r1 <= ar.start.row && t.r2 >= ar.end.row && t.c1 <= ar.start.col && t.c2 >= ar.end.col
        if (t.skip && meets) {
          // Cell by cell: the array's cells the op changes (in the box, outside the unchanged part).
          const k = t.skip
          let changed = 0, cells = 0
          for (let r = ar.start.row; r <= ar.end.row; r++)
            for (let c = ar.start.col; c <= ar.end.col; c++) {
              cells++
              if (r >= t.r1 && r <= t.r2 && c >= t.c1 && c <= t.c2 && !(r >= k.r1 && r <= k.r2 && c >= k.c1 && c <= k.c2)) changed++
            }
          meets = changed > 0
          covers = changed === cells
        }
        // An insert strictly inside the array's rows / columns splits it; a band edit's box covers whole lines.
        const inside = op.k === 'ins' && (op.axis === 'row' ? op.at > ar.start.row && op.at <= ar.end.row : op.at > ar.start.col && op.at <= ar.end.col)
        if ((meets && !covers && op.k !== 'ins') || inside) return null
      }
    }
  }
  return 'the op does not partially overlap a CSE array'
}

/** The category of the first difference line (Incomplete.reason). */
function incompleteReason(lines: string[]): string {
  const l = lines.find((x) => !x.startsWith('(')) ?? ''
  if (l.startsWith('outcome:')) return 'outcome'
  if (l.startsWith('console:')) return 'console'
  if (l.startsWith('$.history.')) return 'history'
  if (/^\$\.sheets\[\d+\]\.props\.pivots/.test(l)) return 'pivot'
  if (/^\$\.sheets\[\d+\]\.props\./.test(l)) return 'props'
  if (/^\$\.sheets\[\d+\]\.cells\.[A-Z]+\d+\.f[:.]/.test(l) || /"f":/.test(l)) return 'formula'
  if (/^\$\.sheets\[\d+\]\.(cells\.[A-Z]+\d+\.st|rows|cols)/.test(l) || /"st":/.test(l)) return 'style'
  if (/^\$\.sheets\[\d+\]\.cells\./.test(l)) return 'value'
  return 'other'
}

/** "<sheet>!<A1>" of any difference inside a cell (value, formula, style, ...), or null. */
function cellIdOf(path: string): string | null {
  const m = /^\$\.sheets\[(\d+)\]\.cells\.([A-Z]+\d+)(?:[.[]|$)/.exec(path)
  return m ? `${m[1]}!${m[2]}` : null
}

/**
 * Why the unexplained differences of a comparison may NOT be resynced away (a reason line, or true
 * for "nothing to go on"), or null when every one descends from an excused cell.
 */
function resyncBlocker(r: { rest: DiffEntry[]; excused: Set<string>; ctx: KnownBugContext | null }, tainted: Set<string>): string | true | null {
  const ctx = r.ctx
  if (!ctx) return true
  const cells: string[] = []
  for (const d of r.rest) {
    const c = cellOf(d, ctx)
    if (!c) return '(not a value difference: formula text, styles, props, names and history are never resynced away)'
    cells.push(c)
  }
  const seeds = new Set([...r.excused, ...tainted])
  if (!seeds.size) return '(no excused cell upstream: nothing to resync from)'
  const downstream = downstreamOf(ctx, seeds)
  const at = (snap: Snapshot, id: string) => {
    const bang = id.indexOf('!')
    return snap.sheets[Number(id.slice(0, bang))]?.cells[id.slice(bang + 1)] as { f?: string; sp?: unknown } | undefined
  }
  for (const c of cells) {
    const literal = [ctx.ref, ctx.live].every((s) => at(s, c)?.f === undefined && !at(s, c)?.sp)
    if (literal) {
      if (!tainted.has(c)) return `(literal ${c} differs and carries no excused provenance)`
      continue
    }
    if (!downstream.has(c)) return `(${c} is not downstream of an excused cell)`
    if (!cellTrusted(ctx, c)) return `(${c}: live does not hold the corrected result)`
  }
  return null
}

/**
 * Differences between live's incremental state and live rebuilt from the same user data (history
 * aside), minus the spill conflicts the incremental rule decides: a contested cell whose
 * incremental owner is the owner it had before the step (moved by an insert / delete), the other
 * contender showing #SPILL! incrementally; those anchors' cells and their dependents. Lines to
 * report, or [].
 */
function incrementalDrift(op: Op, inc: Snapshot, fresh: Snapshot, before: Snapshot | null, liveWb: Side['wb'], freshWb: Side['wb']): string[] {
  const diffs = diffEntries({ ...inc, history: null }, { ...fresh, history: null })
  if (!diffs.length) return []
  type C = { v?: unknown; f?: string; sp?: { row: number; col: number } }
  const at = (snap: Snapshot, sheet: number, key: string) => snap.sheets[sheet]?.cells[key] as C | undefined
  const A1 = (row: number, col: number) => {
    let s = ''
    for (let c = col + 1; c > 0; c = Math.floor((c - 1) / 26)) s = String.fromCharCode(65 + ((c - 1) % 26)) + s
    return `${s}${row + 1}`
  }
  const parse = (k: string): [number, number] => {
    const m = /^([A-Z]+)(\d+)$/.exec(k)!
    return [Number(m[2]) - 1, [...m[1]].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1]
  }
  const n = inc.sheets.length
  const contested = new Set<string>()
  for (const d of diffs) {
    const id = cellOf(d, { ref: fresh, live: inc })
    if (!id) return diffs.slice(0, 12).map(formatDiff)
    const sheet = Number(id.slice(0, id.indexOf('!'))), key = id.slice(id.indexOf('!') + 1)
    const I = at(inc, sheet, key)?.sp, F = at(fresh, sheet, key)?.sp
    if (!I && !F) continue
    if (I && F && I.row === F.row && I.col === F.col) continue
    const [row, col] = parse(key)
    if (I) {
      // The incremental owner must be the one the cell had before the step.
      const was = beforePos(op, n, sheet, row, col)
      const prior = was && before && (before.sheets[sheet]?.cells[A1(was[0], was[1])] as C | undefined)?.sp
      const moved = prior && afterPos(op, n, sheet, prior.row, prior.col)
      if (!moved || moved[0] !== I.row || moved[1] !== I.col) return [`spill owner of ${id}: incremental ${A1(I.row, I.col)} (not its owner before the step), rebuild ${F ? A1(F.row, F.col) : 'none'}`]
      contested.add(`${sheet}!${A1(I.row, I.col)}`)
    }
    if (F) {
      const fv = at(inc, sheet, A1(F.row, F.col))?.v as { error?: string } | undefined
      if (fv?.error !== '#SPILL!') return [`spill owner of ${id}: rebuild ${A1(F.row, F.col)}, which is not #SPILL! incrementally`]
      contested.add(`${sheet}!${A1(F.row, F.col)}`)
    }
  }
  if (!contested.size) return diffs.slice(0, 12).map(formatDiff)
  const ctx: KnownBugContext = { op, diffs, ref: fresh, live: inc, refWb: freshWb, liveWb }
  const downstream = downstreamOf(ctx, contested)
  return diffs.filter((d) => !downstream.has(cellOf(d, ctx)!)).slice(0, 12).map(formatDiff)
}

/**
 * Shrink a failing sequence: cut it after the first mismatching step, then repeatedly delete chunks
 * (halving the chunk size, ddmin-style) and finally single ops while it still fails.
 */
export function shrink(ops: Op[], fails: (ops: Op[]) => boolean = (o) => isMismatch(runLockstep(o)), budget = 4000): Op[] {
  const first = runLockstep(ops)
  let cur = isMismatch(first) ? ops.slice(0, first.step + 1) : ops
  let runs = 0
  const tryOps = (cand: Op[]) => {
    if (runs++ > budget) return false
    return fails(cand)
  }
  for (let chunk = Math.max(1, Math.floor(cur.length / 2)); chunk >= 1; chunk = Math.floor(chunk / 2)) {
    let changed = true
    while (changed) {
      changed = false
      for (let i = 0; i + chunk <= cur.length; ) {
        const cand = [...cur.slice(0, i), ...cur.slice(i + chunk)]
        if (cand.length && tryOps(cand)) {
          cur = cand
          changed = true
        } else i += chunk
      }
    }
  }
  return cur
}

/** One-line A1 description of an op (for the comment column of a repro). */
export function describeOp(op: Op): string {
  const L = (c: number) => {
    let s = ''
    for (c++; c > 0; c = Math.floor((c - 1) / 26)) s = String.fromCharCode(65 + ((c - 1) % 26)) + s
    return s
  }
  const cell = (r: number, c: number) => `${L(c)}${r + 1}`
  const rg = (a: [number, number, number, number]) => `${cell(Math.min(a[0], a[2]), Math.min(a[1], a[3]))}:${cell(Math.max(a[0], a[2]), Math.max(a[1], a[3]))}`
  const sh = (s: number) => `sheet#${s}`
  switch (op.k) {
    case 'set': return `${sh(op.s)} ${cell(op.r, op.c)} := ${JSON.stringify(op.v)}`
    case 'clear': return `${sh(op.s)} clear ${op.what} ${rg(op.a)}`
    case 'ins': case 'del': return `${sh(op.s)} ${op.k === 'ins' ? 'insert' : 'delete'} ${op.n} ${op.axis}(s) at ${op.axis === 'row' ? op.at + 1 : L(op.at)}`
    case 'sort': return `${sh(op.s)} sort ${rg(op.a)} by ${op.keys.map((k) => L(k.col) + (k.desc ? '↓' : '↑')).join(',')}${op.header ? ' (header)' : ''}`
    case 'move': return `${sh(op.s)} cut ${rg(op.a)} -> ${op.ts < 0 ? '' : sh(op.ts) + ' '}${cell(op.r, op.c)}`
    case 'copy': return `${sh(op.s)} copy ${rg(op.a)} -> ${op.ts < 0 ? '' : sh(op.ts) + ' '}${rg(op.d)} (${op.mode}${op.transpose ? ', transpose' : ''})`
    case 'fill': return `${sh(op.s)} fill ${op.dir} ${rg(op.a)}`
    case 'autofill': return `${sh(op.s)} autofill ${rg(op.src)} -> ${rg(op.tgt)}${op.series ? ' (series)' : ''}`
    case 'merge': case 'unmerge': return `${sh(op.s)} ${op.k} ${rg(op.a)}`
    case 'fmt': return `${sh(op.s)} format ${rg(op.a)} with patch #${op.p}`
    case 'lineFmt': return `${sh(op.s)} format whole ${op.axis} ${op.axis === 'row' ? op.i + 1 : L(op.i)} with line patch #${op.p}`
    case 'restore': return `${sh(op.s)} restore default formatting on ${rg(op.a)} (${op.how})`
    case 'size': return `${sh(op.s)} ${op.axis} ${op.i} size ${op.px}`
    case 'hide': return `${sh(op.s)} ${op.hidden ? 'hide' : 'unhide'} ${op.axis} ${op.i}`
    case 'addSheet': return `add sheet ${op.name ?? '(auto)'}${op.at !== undefined ? ' at ' + op.at : ''}`
    case 'renameSheet': return `rename ${sh(op.s)} -> ${op.name}`
    case 'deleteSheet': return `delete ${sh(op.s)}`
    case 'dupSheet': return `duplicate ${sh(op.s)}`
    case 'moveSheet': return `move ${sh(op.s)} to ${op.to}`
    case 'name': return `define name ${op.name} = ${op.f}${op.scope !== undefined ? ' (scope ' + sh(op.scope) + ')' : ''}`
    case 'unname': return `delete name ${op.name}`
    case 'cf': return `${sh(op.s)} CF ${op.rule} on ${rg(op.a)}: ${op.f}`
    case 'dv': return `${sh(op.s)} DV ${op.type} on ${rg(op.a)}: ${op.f.join(' ; ')}`
    case 'chart': return `${sh(op.s)} chart ${op.vals}${op.cats ? ' cats ' + op.cats : ''}`
    case 'spark': return `${sh(op.s)} sparklines ${op.data} in ${rg(op.loc)}`
    case 'pivot': return `pivot of ${sh(op.s)} ${rg(op.a)} -> ${sh(op.ts)} ${cell(op.at[0], op.at[1])}`
    default: return op.k
  }
}

export function formatRepro(ops: Op[], title: string, res?: LockstepResult): string {
  const r = res ?? runLockstep(ops)
  const lines = ops.map((op, i) => `    ${JSON.stringify(op)}, // ${i}: ${describeOp(op)}`)
  const diffs = isMismatch(r) ? r.diffs.map((d) => `  //   ${d}`) : []
  return [
    `// Differential repro: ${title}`,
    ...(isMismatch(r) ? [`//   first mismatch after step ${r.step}:`, ...diffs] : ['//   (no longer fails)']),
    `import { it } from 'vitest'`,
    `import { expectSameBehaviour } from './harness'`,
    ``,
    `it(${JSON.stringify(title)}, () => {`,
    `  expectSameBehaviour([`,
    ...lines,
    `  ])`,
    `})`
  ].join('\n')
}

/** Assert the live core behaves exactly like the reference on `ops` (for pasted repro tests). */
export function expectSameBehaviour(ops: Op[]): void {
  const res = runLockstep(ops)
  if (!res.ok) {
    const what = res.incomplete ? 'could not be checked past step' : 'live core differs from reference after step'
    throw new Error(`${what} ${res.step}${res.step >= 0 ? ` (${describeOp(ops[res.step])})` : ''}:\n  ${res.diffs.join('\n  ')}`)
  }
}


/**
 * Displayed-style equivalence (PROPOSED, needs lead approval). A cell's displayed style is its own
 * style, else its row's, else its column's ('{}' = Normal). A style difference where both cores
 * DISPLAY the same style at that cell is a representation detail, not a difference: one core keeps
 * its own copy of the line style on the cell, the other inherits the same line style (or keeps a
 * default-equivalent style where the other has none outside any formatted line). Applies to a
 * cell's .st (everything else about the cell is compared separately), and to a whole cell present
 * on one side only when that cell holds nothing but such a style.
 */
export function sameDisplayedStyle(d: DiffEntry, ref: Snapshot, live: Snapshot): boolean {
  const m = /^\$\.sheets\[(\d+)\]\.cells\.([A-Z]+)(\d+)(\.st)?$/.exec(d.path)
  if (!m) return false
  const i = Number(m[1]), key = m[2] + m[3], row = Number(m[3]) - 1
  const col = [...m[2]].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1
  type S = { cells: Record<string, { st?: string; v?: unknown } & Record<string, unknown>>; rows: Record<string, { st?: string }>; cols: Record<string, { st?: string }> }
  const shown = (snap: Snapshot) => {
    const s = snap.sheets[i] as unknown as S | undefined
    return s?.cells[key]?.st ?? s?.rows[row]?.st ?? s?.cols[col]?.st ?? '{}'
  }
  if (shown(ref) !== shown(live)) return false
  if (m[4]) return true
  const at = (snap: Snapshot) => (snap.sheets[i] as unknown as S | undefined)?.cells[key]
  const bare = (c: Record<string, unknown> | undefined) => !c || (Object.keys(c).every((k) => k === 'v' || k === 'st') && (c.v === null || c.v === undefined))
  const r = at(ref), l = at(live)
  return (!r || !l) && bare(r) && bare(l)
}

export const CASCADE_ID = 'v1-cascade-from-known-bug'
/** Style classes whose divergence persists in the cores' representation: resync right after them. */
// (also the paste classes whose cells stay apart until a resync: array ranges and empty-text literals)
const STYLE_DIVERGENCE_IDS = new Set(['v1-normal-does-not-override-line-style', 'v1-cut-drops-inherited-line-style', 'v1-copy-drops-inherited-line-style', 'v1-line-format-drops-inherited-line-style', 'v1-cut-whole-cse-array-drops-array', 'v1-paste-drops-cse-array', 'v1-paste-values-drops-empty-text'])
export const REBUILD_ID = 'v1-incremental-differs-from-rebuild'

/**
 * The reference re-derives the step itself. Differences no allowlist entry explains are accepted
 * only if ALL of them are cell values / spills DOWNSTREAM (spills and transitive formula dependents)
 * of a cell an explicit entry excused in the same step — never free-standing — and, after rebuilding
 * the reference from its OWN user state (fresh engine, full recalc) with every excused cell
 * overwritten by live's value, the reference's own engine produces live's result on every one of
 * those cells (counted as CASCADE_ID). REBUILD_ID (no excused upstream cell; v1's incremental result
 * differs from its own rebuild) is retired by the lead's rule (2026-11-11): such a step fails.
 * Returns the ids to count, or null.
 */
function rederive(ctx: KnownBugContext, bugs: KnownReferenceBug[]): string[] | null {
  const explained = new Set<string>()
  const used = new Set<string>()
  const rest: DiffEntry[] = []
  for (const d of ctx.diffs) {
    const cell = cellOf(d, ctx)
    if (!cell) return null
    const bug = bugs.find((b) => b.explains(ctx, d))
    if (bug) {
      explained.add(cell)
      used.add(bug.id)
    } else rest.push(d)
  }
  if (!rest.length || !explained.size) return null
  const downstream = downstreamOf(ctx, explained)
  // Downstream of an excused cell AND the corrected result (v1 re-evaluating it with every trusted
  // excused area holding live's values): see cellTrusted.
  if (rest.some((d) => !downstream.has(cellOf(d, ctx)!) || !cellTrusted(ctx, cellOf(d, ctx)!))) return null
  return [...used, CASCADE_ID]
}
