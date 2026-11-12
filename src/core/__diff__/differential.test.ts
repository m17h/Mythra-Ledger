/**
 * Differential suite: random op sequences must behave identically on the frozen pre-rewrite core
 * (src/reference/v1/core) and the live core. See docs/PERFORMANCE_PLAN.md, "How to run the safety
 * net and benchmarks".
 *
 *   npx vitest run src/core/__diff__                fast tier (runs in the normal test suite)
 *   npm run test:diff:long                          long tier (thousands of longer sequences)
 *   DIFF_SEED=1234 npx vitest run src/core/__diff__  just one seed (prints its ops)
 *   DIFF_SEQS / DIFF_STEPS / DIFF_BASE               override count, length, first seed
 *   DIFF_FINGERPRINT=<file>                          write one result line per seed (diff two runs)
 *
 * A failure is shrunk to a minimal sequence and printed as a ready-to-paste test. The summary line
 * "[diff] …" reports order-ambiguous reference steps and KNOWN_REFERENCE_BUGS hits.
 */
import { afterAll, describe, expect, it } from 'vitest'
import { readdirSync, statSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { type LockstepResult, BAND_CLASS_ID, canonicaliseCellOrder, CSE_CLASS_ID, CSE_SORT_CLASS_ID, cseRefusalBlocker, formatRepro, isMismatch, runLockstep, shrink, sameDisplayedStyle, sortOverCseBlocker } from './harness'
import { generate, type Op } from './ops'
import { applyOp, newSide } from './apply'
import { LIVE, REF } from './impl'
import { diffEntries, diffSnapshots, snapshot } from './snapshot'
import { circularCells, explainAll, explainsEvery, KNOWN_LIVE_LIMITATIONS, KNOWN_REFERENCE_BUGS } from './knownReferenceBugs'
import { KNOWN_BUG_BASELINE, SHARE_SLACK } from './knownBugBaseline'
import { PENDING_FAMILIES, PENDING_LIVE_FIXES } from './pendingLiveFixes'

const env = (globalThis as { process?: { env: Record<string, string | undefined> } }).process?.env ?? {}
const LONG = env.DIFF_LONG === '1'
const ONE = env.DIFF_SEED !== undefined ? Number(env.DIFF_SEED) : undefined
const SEQS = Number(env.DIFF_SEQS ?? (LONG ? 10000 : 1200))
const STEPS = Number(env.DIFF_STEPS ?? (LONG ? 80 : 40))
const BASE = Number(env.DIFF_BASE ?? (LONG ? 100_000 : 1))
const BATCH = Number(env.DIFF_BATCH) || (LONG ? 250 : 100)
/** DIFF_MEMLOG=1: after every batch, print the process memory (after a full GC when --expose-gc is on). */
const MEMLOG = env.DIFF_MEMLOG === '1'
function memLine(label: string): void {
  const g = (globalThis as { gc?: () => void }).gc
  if (g) {
    g()
    g()
  }
  const m = process.memoryUsage()
  const mb = (x: number) => (x / 2 ** 20).toFixed(0)
  process.stderr.write(`[mem] ${label} heapUsed=${mb(m.heapUsed)} external=${mb(m.external)} arrayBuffers=${mb(m.arrayBuffers)} rss=${mb(m.rss)} MB${g ? '' : ' (no gc)'}\n`)
}
/** The pending-live-fixes skip list applies to the default fast tier only (its seeds fail at these settings). */
const PENDING: ReadonlyMap<number, string> = !LONG && STEPS === 40 ? PENDING_LIVE_FIXES : new Map()
/** DIFF_FINGERPRINT: one line per seed (outcome, step, hits, resyncs), written in afterAll. */
const FINGERPRINT = env.DIFF_FINGERPRINT
const fingerprints: string[] = []

/**
 * Source files of the two cores modified after this process started. Other agents edit the live
 * core while the suite runs; a run that loaded some files before such an edit and some after (or
 * whose results are compared with a later replay) mixes two versions of the code, and its
 * failures may not reproduce. The summary warns when this list is not empty.
 */
function sourcesChangedSinceStart(): string[] {
  const t0 = performance.timeOrigin
  const out: string[] = []
  const walk = (dir: string) => {
    let names: string[]
    try {
      names = readdirSync(dir)
    } catch {
      return
    }
    for (const n of names) {
      const f = join(dir, n)
      if (n === '__diff__' || n === 'node_modules') continue
      const st = statSync(f)
      if (st.isDirectory()) walk(f)
      else if (/\.tsx?$/.test(n) && !/\.test\.tsx?$/.test(n) && st.mtimeMs > t0) out.push(f)
    }
  }
  for (const d of ['src/core', 'src/reference/v1/core']) walk(d)
  return out
}

interface Failure {
  seed: number
  step: number
  diffs: string[]
}

/** The pending-live-fixes report line (printed with the summary in afterAll). */
let pendingReport = ''

const stats = {
  seqs: 0, steps: 0, compared: 0, ambiguousSteps: 0, ambiguousSeqs: 0, incomplete: 0, resyncs: 0, resyncSeqs: 0,
  knownBugs: new Map<string, { steps: number; seeds: number[] }>(),
  /** Incomplete sequences per reason (Incomplete.reason), with an example seed. */
  incompleteBy: new Map<string, { n: number; seed: number }>(),
  /** Per op family: ops generated / ops actually compared (sequences cut short by a mismatch or an incomplete stop compare fewer). */
  families: new Map<string, { total: number; compared: number }>(),
  /** Seeds skipped as pending live fixes (pendingLiveFixes.ts), per family. */
  pending: new Map<string, number[]>()
}

/** Op family for the coverage report: the op kind, plus the paste mode and fill size class where they matter. */
function family(op: Op): string {
  if (op.k === 'copy') return `copy:${op.mode}`
  if (op.k === 'fill' || op.k === 'autofill') {
    const a = op.k === 'fill' ? op.a : op.tgt
    const n = Math.abs(a[2] - a[0]) + 1
    return `${op.k}${n >= 4096 ? ':block' : n >= 63 ? ':group' : ''}`
  }
  if (op.k === 'sort') return Math.max(op.a[0], op.a[2]) >= 4095 ? 'sort:block' : 'sort'
  if (op.k === 'set' && op.v.startsWith('=')) return /\b[A-Za-z_][\w ]*:\w+!|\[|SUMIFS|COUNTIFS|AVERAGEIFS|MAXIFS|MINIFS|XLOOKUP|XMATCH/i.test(op.v) ? 'set:formula+' : 'set:formula'
  return op.k
}

/** Run one seed; returns a failure or null. Records ambiguity / known-bug statistics. */
function run(seed: number, steps: number, onResult?: (ops: Op[], res: LockstepResult) => void): Failure | null {
  const ops = generate(seed, { steps })
  const res = runLockstep(ops)
  onResult?.(ops, res)
  if (FINGERPRINT) fingerprints.push(`${seed} ${res.ok ? 'ok' : res.incomplete ? 'incomplete:' + res.reason : 'MISMATCH'} @${res.ok ? '-' : res.step} hits=${res.ok || res.incomplete ? res.knownBugs.map((h) => h.id + '@' + h.step).join(',') : '-'} resyncs=${res.ok || res.incomplete ? res.resyncs.join(',') : '-'}${res.ok ? '' : ' ' + JSON.stringify(res.diffs.slice(0, 3))}`)
  stats.seqs++
  stats.steps += ops.length
  const compared = isMismatch(res) ? Math.max(0, res.step) : res.compared
  ops.forEach((op, i) => {
    const f = stats.families.get(family(op)) ?? { total: 0, compared: 0 }
    f.total++
    if (i < compared) f.compared++
    stats.families.set(family(op), f)
  })
  if (isMismatch(res)) return { seed, step: res.step, diffs: res.diffs }
  stats.compared += res.compared
  if (res.ambiguous.length) {
    stats.ambiguousSeqs++
    stats.ambiguousSteps += res.ambiguous.length
  }
  const seen = new Set<string>()
  for (const h of res.knownBugs) {
    const e = stats.knownBugs.get(h.id) ?? { steps: 0, seeds: [] }
    e.steps++
    if (!seen.has(h.id)) e.seeds.push(seed)
    seen.add(h.id)
    stats.knownBugs.set(h.id, e)
  }
  if (!res.ok) {
    stats.incomplete++
    const e = stats.incompleteBy.get(res.reason) ?? { n: 0, seed }
    e.n++
    stats.incompleteBy.set(res.reason, e)
  }
  if (res.resyncs.length) {
    stats.resyncs += res.resyncs.length
    stats.resyncSeqs++
  }
  return null
}

function fail(failures: Failure[], steps: number): never {
  const f = failures[0]
  const min: Op[] = shrink(generate(f.seed, { steps }))
  const repro = formatRepro(min, `diff seed ${f.seed} (steps ${steps})`)
  console.log(repro)
  const others = failures.length > 1 ? `\n\nAlso failing in this batch: seeds ${failures.slice(1).map((x) => x.seed).join(', ')}` : ''
  return expect.fail(`differential mismatch for seed ${f.seed} after step ${f.step}:\n  ${f.diffs.join('\n  ')}\n\nMinimal repro (${min.length} ops):\n${repro}${others}`)
}

describe('differential: live core vs frozen reference', () => {
  afterAll(() => {
    if (FINGERPRINT && fingerprints.length) writeFileSync(FINGERPRINT, fingerprints.sort((a, b) => parseInt(a) - parseInt(b)).join('\n') + '\n')
    const changed = stats.seqs ? sourcesChangedSinceStart() : []
    if (changed.length) console.warn(`[diff] WARNING: ${changed.length} core source file(s) changed while this run was in progress (e.g. ${changed.slice(0, 3).join(', ')}): its results may mix two versions of the code; re-run before reading anything into a failure.`)
    if (!stats.seqs) return
    const bugs = [...stats.knownBugs].map(([id, e]) => `${id}: ${e.steps} step(s) in ${e.seeds.length} seq(s), e.g. seed ${e.seeds[0]}`)
    console.log(
      `[diff] ${stats.seqs} sequences; order-ambiguous reference steps: ${stats.ambiguousSteps} in ${stats.ambiguousSeqs} sequence(s); ` +
        `known reference bugs: ${bugs.length ? bugs.join('; ') : 'none hit'}; resyncs after a known-bug divergence: ${stats.resyncs} in ${stats.resyncSeqs} seq(s); pending live fixes skipped: ${[...stats.pending].map(([f, s]) => `${f} ${s.length}`).join(', ') || 'none'}; incomplete: ${stats.incomplete} (${[...stats.incompleteBy].map(([r, e]) => `${r} ${e.n}, e.g. seed ${e.seed}`).join('; ') || 'none'}); ops compared: ${stats.compared} of ${stats.steps}`
    )
    const fam = [...stats.families].sort((a, b) => b[1].total - a[1].total)
    if (pendingReport) console.log(pendingReport)
    console.log('[diff] coverage (ops compared / generated, per family): ' + fam.map(([k, f]) => `${k} ${f.compared}/${f.total}`).join(', '))
  })
  if (ONE !== undefined) {
    // The same timeout as a batch: a slow seed (e.g. 590, about 3 s) must not "fail" its replay on
    // vitest's 5 s default. The sequence runs once; its ops are printed with that result.
    it(`seed ${ONE}`, { timeout: LONG ? 600_000 : 60_000 }, () => {
      const f = run(ONE, STEPS, (ops, res) => console.log(formatRepro(ops, `seed ${ONE}`, res)))
      if (f) fail([f], STEPS)
    })
    return
  }
  const batches = Math.ceil(SEQS / BATCH)
  for (let b = 0; b < batches; b++) {
    const from = BASE + b * BATCH
    const to = Math.min(BASE + SEQS, from + BATCH)
    it(`seeds ${from}..${to - 1} (${STEPS} steps each)`, { timeout: LONG ? 600_000 : 60_000 }, () => {
      const failures: Failure[] = []
      for (let seed = from; seed < to; seed++) {
        const pending = PENDING.get(seed)
        if (pending) {
          stats.pending.set(pending, [...(stats.pending.get(pending) ?? []), seed])
          continue
        }
        const f = run(seed, STEPS)
        if (f) failures.push(f)
      }
      if (MEMLOG) memLine(`after seeds ${from}..${to - 1}`)
      if (failures.length) fail(failures, STEPS)
    })
  }

  // Report-only: which pending-live-fix seeds still fail (and where), and which now pass and should
  // come off the list. Never fails the suite; the lead owns the list.
  if (PENDING.size && SEQS >= 600) {
    it('pending live fixes (pendingLiveFixes.ts): report which still fail', { timeout: 300_000 }, () => {
      const still: string[] = [], passing: number[] = []
      for (const [seed, fam] of PENDING) {
        if (seed < BASE || seed >= BASE + SEQS) continue
        const res = runLockstep(generate(seed, { steps: STEPS }))
        if (isMismatch(res)) still.push(`${seed} (${fam} @${res.step}: ${(res.diffs[res.diffs.length - 1] ?? '').slice(0, 90)})`)
        else passing.push(seed)
      }
      const fams = Object.entries(PENDING_FAMILIES).map(([k, v]) => `${k}: ${v}`)
      pendingReport = (`[diff] pending live fixes: ${still.length} still failing; ${passing.length ? `NOW PASSING (take off the list): ${passing.join(', ')}` : 'none passing yet'}\n  ${[...fams, ...still].join('\n  ')}`)
    })
  }

  // A real regression must not hide behind an allowlist entry: each entry's share of excused steps
  // (and the resync / cut-short rates) may not grow past 2x its recorded baseline. Statistical, so
  // only for runs of >= 600 sequences; a small absolute slack keeps near-zero baselines from flaking.
  if (SEQS >= 600) {
    it('known-bug shares stay within 2x their baseline (knownBugBaseline.ts)', () => {
      const shares = currentShares()
      console.log('[diff] shares (per step): ' + JSON.stringify(shares))
      const over: string[] = []
      for (const [key, share] of Object.entries(shares)) {
        const base = KNOWN_BUG_BASELINE.shares[key as keyof typeof KNOWN_BUG_BASELINE.shares]
        if (base === undefined) {
          if (share > SHARE_SLACK) over.push(`${key}: ${share.toFixed(4)} has no baseline (add it to knownBugBaseline.ts with the lead's OK)`)
          continue
        }
        const limit = 2 * base + SHARE_SLACK
        if (share > limit) over.push(`${key}: ${share.toFixed(4)} > limit ${limit.toFixed(4)} (baseline ${base})`)
      }
      expect(over, 'an allowlist class excuses far more than its baseline: look for a real regression hiding behind it').toEqual([])
    })
  }
})

function currentShares(): Record<string, number> {
  const out: Record<string, number> = {}
  const per = stats.steps || 1
  for (const [id, e] of stats.knownBugs) out[id] = e.steps / per
  out.resyncs = stats.resyncs / per
  out.incomplete = stats.incomplete / Math.max(1, stats.seqs)
  // Each incomplete reason has its own budget: a new reason cannot hide inside the total.
  for (const [reason, e] of stats.incompleteBy) out[`incomplete:${reason}`] = e.n / Math.max(1, stats.seqs)
  return out
}

describe('differential harness self-checks', () => {
  it('generation is deterministic', () => {
    expect(generate(42, { steps: 40 })).toEqual(generate(42, { steps: 40 }))
  })

  it('a hand-written sequence passes', () => {
    const ops: Op[] = [
      { k: 'set', s: 0, r: 0, c: 0, v: '1' },
      { k: 'set', s: 0, r: 1, c: 0, v: '=A1*2' },
      { k: 'ins', s: 0, axis: 'row', at: 0, n: 1 },
      { k: 'undo' },
      { k: 'redo' }
    ]
    expect(runLockstep(ops).ok).toBe(true)
  })

  it('the reference agrees with itself (canonical order, both cell orders)', () => {
    for (let seed = 1; seed <= 30; seed++) {
      const res = runLockstep(generate(seed, { steps: 30 }), { sides: [REF, REF] })
      expect(res.ok, `seed ${seed}`).toBe(true)
    }
  })

  it('canonicaliseCellOrder keeps entries and objects, only reorders', () => {
    const side = newSide(REF)
    for (const [r, c] of [[5, 1], [0, 3], [2, 2], [0, 0]]) applyOp(side, { k: 'set', s: 0, r, c, v: String(r + c) })
    const cells = side.wb.sheets[0].cells
    const before = new Map(cells)
    canonicaliseCellOrder(side.wb, 'rowMajor')
    const keys = [...cells.keys()]
    expect(keys).toEqual([...keys].sort((a, b) => a - b))
    for (const [k, v] of before) expect(cells.get(k)).toBe(v)
    canonicaliseCellOrder(side.wb, 'reverse')
    expect([...cells.keys()]).toEqual([...keys].reverse())
    expect(side.wb.sheets[0].usedRange()).toEqual({ start: { row: 0, col: 0 }, end: { row: 5, col: 3 } })
  })

  for (const bug of KNOWN_REFERENCE_BUGS) {
    it(`known reference bug "${bug.id}" still reproduces and is matched narrowly`, () => {
      const raw = runLockstep(bug.repro, { knownBugs: [] })
      expect(raw.ok, 'repro must differ without the allowlist (else remove the entry)').toBe(false)
      const res = runLockstep(bug.repro)
      expect(res.ok && res.knownBugs.length > 0, "the allowlist must accept the repro").toBe(true)
      if (bug.afterResyncOnly) {
        // Applies only right after a resync (which a replay cannot reproduce step by step): the entry
        // must be credited, and the allowlist without it must reject the repro.
        expect(res.ok && res.resyncs.length > 0 && res.knownBugs.some((h) => h.id === bug.id)).toBe(true)
        expect(runLockstep(bug.repro, { knownBugs: KNOWN_REFERENCE_BUGS.filter((b) => b !== bug) }).ok, 'needed for its repro').toBe(false)
        return
      }
      // Narrow: the allowlist explains the real differences of the last step (this entry is part of
      // the explanation), but not one extra unrelated difference.
      const ref = newSide(REF), live = newSide(LIVE)
      const ce = console.error
      console.error = () => {}
      let refBefore = snapshot(ref.wb)
      let liveBefore = snapshot(live.wb)
      for (const op of bug.repro) {
        canonicaliseCellOrder(ref.wb, 'rowMajor')
        refBefore = snapshot(ref.wb)
        liveBefore = snapshot(live.wb)
        applyOp(ref, op)
        applyOp(live, op)
      }
      console.error = ce
      const sr = snapshot(ref.wb), sl = snapshot(live.wb)
      const diffs = diffEntries(sr, sl)
      const op = bug.repro[bug.repro.length - 1]
      const ctx = { op, diffs, ref: sr, live: sl, refWb: ref.wb, liveWb: live.wb, liveCircular: circularCells(live.wb), refBefore, liveBefore }
      // This entry alone explains every difference (other entries may also claim them; order decides hits).
      expect(explainsEvery(bug, ctx), "the entry must explain its own repro on its own").toBe(true)
      expect(explainAll(KNOWN_REFERENCE_BUGS, { ...ctx, diffs: [...diffs, { path: '$.sheets[0].cells.Z99.v', ref: 1, live: 2 }] })).toBe(null)
      expect(explainAll(KNOWN_REFERENCE_BUGS, { ...ctx, diffs: [...diffs, { path: '$.sheets[0].props.merges', ref: [], live: ['x'] }] })).toBe(null)
      expect(explainAll(KNOWN_REFERENCE_BUGS, { ...ctx, diffs: [] })).toBe(null)
      if (bug.id === 'v1-move-truncates-transpose-spill') expect(diffs.some((d) => bug.explains({ ...ctx, op: { k: 'undo' } }, d))).toBe(false)
      // A formula-text difference on an explained cell is never excused.
      const cellPath = diffs.find((d) => /\.cells\.[A-Z]+\d+/.test(d.path))!.path.replace(/(\.cells\.[A-Z]+\d+).*/, '$1.f')
      expect(diffs.some((d) => bug.explains(ctx, d))).toBe(true)
      expect(bug.explains(ctx, { path: cellPath, ref: 'A1', live: 'B1' })).toBe(false)
    })
  }

  for (const lim of KNOWN_LIVE_LIMITATIONS) {
    it(`known live limitation "${lim.id}" still reproduces and is matched only by itself`, () => {
      expect(runLockstep(lim.repro, { liveLimitations: [] }).ok, 'repro must differ without the entry (else retire it)').toBe(false)
      const res = runLockstep(lim.repro)
      expect(res.ok && res.knownBugs.some((h) => h.id === lim.id), 'the entry must accept its repro').toBe(true)
    })
  }

  it(`"${CSE_CLASS_ID}": only a refusal that leaves live unchanged, on a partial overlap, then a resync`, () => {
    const cut: Op[] = [{ k: 'cse', s: 0, a: [5, 2, 6, 2], f: 'C1:C2*2' }, { k: 'move', s: 0, a: [5, 2, 5, 2], ts: -1, r: 0, c: 3 }]
    expect(runLockstep(cut, { knownBugs: [] }).ok, 'v1 lets the cut through; live refuses').toBe(false)
    const res = runLockstep(cut)
    expect(res.ok && res.knownBugs.some((h) => h.id === CSE_CLASS_ID) && res.resyncs.includes(1)).toBe(true)
    // Narrow: not when the op covers the whole array, not when live's state changed.
    const side = newSide(LIVE)
    applyOp(side, cut[0])
    const before = snapshot(side.wb)
    expect(cseRefusalBlocker(cut[1], before, before)).toBe(null)
    expect(cseRefusalBlocker({ k: 'move', s: 0, a: [5, 2, 6, 2], ts: -1, r: 0, c: 3 }, before, before)).not.toBe(null)
    expect(cseRefusalBlocker({ k: 'set', s: 0, r: 0, c: 0, v: '1' }, before, before)).not.toBe(null)
    applyOp(side, { k: 'set', s: 0, r: 0, c: 0, v: '1' })
    expect(cseRefusalBlocker(cut[1], before, snapshot(side.wb))).not.toBe(null)
  })

  it(`"${CSE_CLASS_ID}": a fill changes its target but its source (a single line fills from the line before)`, () => {
    const side = newSide(LIVE)
    applyOp(side, { k: 'cse', s: 0, a: [5, 4, 6, 4], f: 'E1:E2*2' })
    const before = snapshot(side.wb)
    // Fill down E6:F9: the source row 6 keeps E6, E7 changes: part of the array.
    expect(cseRefusalBlocker({ k: 'fill', s: 0, a: [5, 4, 8, 5], dir: 'down' }, before, before)).toBe(null)
    // Fill down E5:E9 rewrites E6 and E7 (the whole array): not a partial change.
    expect(cseRefusalBlocker({ k: 'fill', s: 0, a: [4, 4, 8, 4], dir: 'down' }, before, before)).not.toBe(null)
    // Fill right E6:E7 (one column) is filled from column D: it changes the whole array.
    expect(cseRefusalBlocker({ k: 'fill', s: 0, a: [5, 4, 6, 4], dir: 'right' }, before, before)).not.toBe(null)
    // Fill right E7:E9 (one column) changes E7 only.
    expect(cseRefusalBlocker({ k: 'fill', s: 0, a: [6, 4, 8, 4], dir: 'right' }, before, before)).toBe(null)
  })

  it(`"${CSE_SORT_CLASS_ID}": only a refused sort that would move a whole CSE array's rows, then a resync`, () => {
    const setup: Op[] = [
      { k: 'set', s: 0, r: 5, c: 1, v: '1' },
      { k: 'set', s: 0, r: 6, c: 1, v: '2' },
      { k: 'set', s: 0, r: 7, c: 1, v: '3' },
      { k: 'cse', s: 0, a: [5, 2, 6, 2], f: 'B6:B7*2' }
    ]
    const desc: Op = { k: 'sort', s: 0, a: [5, 1, 7, 2], keys: [{ col: 1, desc: true }] }
    expect(runLockstep([...setup, desc], { knownBugs: [] }).ok, 'v1 sorts the array; live refuses').toBe(false)
    const res = runLockstep([...setup, desc, { k: 'set', s: 0, r: 9, c: 0, v: '=SUM(C6:C7)' }])
    expect(res.ok && res.knownBugs.some((h) => h.id === CSE_SORT_CLASS_ID && h.step === 4) && res.resyncs.includes(4)).toBe(true)
    const side = newSide(LIVE)
    for (const op of setup) applyOp(side, op)
    const before = snapshot(side.wb)
    expect(sortOverCseBlocker(desc, before, before, side.wb)).toBe(null)
    // Narrow: not when the sort keeps the array's rows (already ascending), not on a partial overlap,
    // not without an array, not when live's state changed.
    expect(sortOverCseBlocker({ ...desc, keys: [{ col: 1 }] }, before, before, side.wb)).not.toBe(null)
    expect(sortOverCseBlocker({ ...desc, a: [6, 1, 7, 2] }, before, before, side.wb)).not.toBe(null)
    expect(sortOverCseBlocker({ ...desc, a: [5, 0, 7, 1] }, before, before, side.wb)).not.toBe(null)
    applyOp(side, { k: 'set', s: 0, r: 0, c: 0, v: '1' })
    expect(sortOverCseBlocker(desc, before, snapshot(side.wb), side.wb)).not.toBe(null)
  })

  it(`"${BAND_CLASS_ID}": the undo / redo is compared before the held-back resync, stale boxes over content resync at once`, () => {
    // Insert above the array, then undo (v1's stale box matches again: no resync) and redo.
    const moved: Op[] = [{ k: 'cse', s: 0, a: [5, 2, 6, 2], f: 'C1:C2*2' }, { k: 'set', s: 0, r: 0, c: 2, v: '4' }, { k: 'ins', s: 0, axis: 'row', at: 2, n: 2 }, { k: 'undo' }, { k: 'redo' }, { k: 'set', s: 0, r: 0, c: 0, v: '=SUM(C8:C9)' }]
    expect(runLockstep(moved, { knownBugs: [] }).ok).toBe(false)
    const res = runLockstep(moved)
    expect(res.ok && res.knownBugs.filter((h) => h.id === BAND_CLASS_ID).map((h) => h.step)).toEqual([2, 4])
    // One resync, held back from step 4 (the redo) to before step 5; none after the undo.
    expect(res.ok && res.resyncs).toEqual([4])
    // Deleting every row the array formula reads: live #REF! in every member (corrected result).
    expect(runLockstep([{ k: 'cse', s: 0, a: [4, 2, 5, 2], f: 'C1:C2*2' }, { k: 'del', s: 0, axis: 'row', at: 0, n: 2 }]).ok).toBe(true)
    // v1's stale box over a literal (v1 overwrites it with a spill, and its undo loses it): resync now.
    const lit: Op[] = [{ k: 'set', s: 0, r: 9, c: 0, v: '7' }, { k: 'cse', s: 0, a: [7, 0, 8, 0], f: 'A1:A2*2' }, { k: 'del', s: 0, axis: 'row', at: 5, n: 1 }, { k: 'undo' }]
    const r2 = runLockstep(lit)
    expect(r2.ok && r2.resyncs).toEqual([2])
    // ...and over a formula, which must hold its own corrected result.
    expect(runLockstep([{ k: 'set', s: 0, r: 9, c: 5, v: '=3.31/$B9' }, { k: 'cse', s: 0, a: [7, 5, 8, 5], f: 'F1:F2*2' }, { k: 'del', s: 0, axis: 'row', at: 6, n: 1 }]).ok).toBe(true)
    // Narrow: the same differences are not explained under another band edit (wrong shift).
    const bug = KNOWN_REFERENCE_BUGS.find((b) => b.id === BAND_CLASS_ID)!
    const ref = newSide(REF), live = newSide(LIVE)
    for (const op of bug.repro) {
      canonicaliseCellOrder(ref.wb, 'rowMajor')
      applyOp(ref, op)
      applyOp(live, op)
    }
    const sr = snapshot(ref.wb), sl = snapshot(live.wb)
    const diffs = diffEntries(sr, sl)
    const ctx = { op: bug.repro[1], diffs, ref: sr, live: sl, refWb: ref.wb, liveWb: live.wb }
    expect(diffs.length > 0 && diffs.every((d) => bug.explains(ctx, d))).toBe(true)
    expect(diffs.some((d) => bug.explains({ ...ctx, op: { k: 'undo' } }, d))).toBe(false)
    expect(diffs.some((d) => /\.ar\./.test(d.path) && bug.explains({ ...ctx, bandOp: { k: 'del', s: 0, axis: 'row', at: 8, n: 2 } }, d))).toBe(false)
    expect(diffs.some((d) => /\.ar\./.test(d.path) && bug.explains({ ...ctx, bandOp: { k: 'del', s: 0, axis: 'col', at: 0, n: 1 } }, d))).toBe(false)
  })

  it('v1-dynamic-self-reference also resolves INDIRECT with a computed argument (C6 <-> D6 =INDIRECT("C"&6))', () => {
    const ops: Op[] = [
      { k: 'set', s: 0, r: 4, c: 3, v: '=INDIRECT("C"&6)' },
      { k: 'set', s: 0, r: 4, c: 2, v: '=AND(COUNTIF(D3:$G$7,2),ROW(A7))' },
      { k: 'set', s: 0, r: 6, c: 3, v: '=E6' },
      { k: 'set', s: 0, r: 2, c: 6, v: '=ROWS($A$2:D6)' },
      { k: 'ins', s: 0, axis: 'row', at: 1, n: 1 }
    ]
    expect(runLockstep(ops, { knownBugs: [] }).ok, 'v1 misses the cycle the insert creates').toBe(false)
    const res = runLockstep(ops)
    expect(res.ok && res.knownBugs.map((h) => h.id)).toEqual(['v1-dynamic-self-reference'])
  })

  it('snapshot diff sees value, formula, style and history differences', () => {
    const a = newSide(LIVE), b = newSide(LIVE)
    applyOp(a, { k: 'set', s: 0, r: 0, c: 0, v: '1' })
    applyOp(b, { k: 'set', s: 0, r: 0, c: 0, v: '1.001' })
    expect(diffSnapshots(snapshot(a.wb), snapshot(b.wb)).join()).toContain('A1.v')
    applyOp(b, { k: 'set', s: 0, r: 0, c: 0, v: '1' })
    applyOp(b, { k: 'clear', s: 0, a: [5, 5, 5, 5], what: 'all' })
    applyOp(b, { k: 'set', s: 0, r: 5, c: 5, v: 'x' })
    applyOp(b, { k: 'clear', s: 0, a: [5, 5, 5, 5], what: 'all' })
    expect(diffSnapshots(snapshot(a.wb), snapshot(b.wb)).join()).toContain('history')
    applyOp(a, { k: 'fmt', s: 0, a: [0, 0, 0, 0], p: 0 })
    expect(diffSnapshots(snapshot(a.wb), snapshot(b.wb)).join()).toContain('A1.st')
    // ...but tiny float noise and generated ids don't count.
    expect(diffSnapshots({ x: 0.1 + 0.2, id: 1 }, { x: 0.3, id: 1 })).toEqual([])
  })

  it('shrinks to the ops that matter', () => {
    const ops = generate(7, { steps: 40 })
    const marker = ops.findIndex((o) => o.k === 'set' && o.v.startsWith('='))
    const needle = ops[marker]
    // Pretend the bug needs that one formula plus any later structural op.
    const fails = (xs: Op[]) => xs.includes(needle) && xs.some((x, i) => i > xs.indexOf(needle) && (x.k === 'ins' || x.k === 'del'))
    if (!fails(ops)) return
    const min = shrink(ops, fails)
    expect(min.length).toBe(2)
    expect(min[0]).toBe(needle)
  })
  it('displayed-style equivalence: an own copy of the line style equals inheriting it; a real display difference still fails', () => {
    // seed 101048: live's spill cell E9 carries column E's bold, v1's inherits it.
    const spill: Op[] = [{ k: 'set', s: 0, r: 10, c: 2, v: '=6' }, { k: 'set', s: 0, r: 5, c: 4, v: '=TRANSPOSE(C10:$F13)' }, { k: 'lineFmt', s: 0, axis: 'col', i: 4, p: 0 }]
    expect(runLockstep(spill).ok).toBe(true)
    const st = (s: string | undefined) => (s === undefined ? {} : { st: s })
    const snap = (cell: string | undefined, col: string | undefined) => ({ sheets: [{ cells: { E9: { v: 0, ...st(cell) } }, rows: {}, cols: { 4: st(col) } }] }) as never
    const d = { path: '$.sheets[0].cells.E9.st', ref: undefined, live: '{"font":{"bold":true}}' }
    expect(sameDisplayedStyle(d, snap(undefined, '{"font":{"bold":true}}'), snap('{"font":{"bold":true}}', '{"font":{"bold":true}}'))).toBe(true)
    // Not when the displayed styles differ: Normal set on the cell inside the bold column, or another style.
    expect(sameDisplayedStyle({ ...d, live: '{}' }, snap(undefined, '{"font":{"bold":true}}'), snap('{}', '{"font":{"bold":true}}'))).toBe(false)
    expect(sameDisplayedStyle(d, snap(undefined, undefined), snap('{"font":{"bold":true}}', undefined))).toBe(false)
    // A one-sided cell holding a value too is not a style-only difference.
    expect(sameDisplayedStyle({ path: '$.sheets[0].cells.E9', ref: undefined, live: { v: 0, st: '{}' } }, { sheets: [{ cells: {}, rows: {}, cols: {} }] } as never, snap('{}', undefined))).toBe(false)
    // The Normal-inside-a-formatted-line difference still needs its class.
    const normal = KNOWN_REFERENCE_BUGS.find((b) => b.id === 'v1-normal-does-not-override-line-style')!
    expect(runLockstep(normal.repro, { knownBugs: [] }).ok).toBe(false)
  })

  it('band tracking survives steps that add no history entry (seeds 102583, 105465)', () => {
    expect(runLockstep([{ k: 'cse', s: 0, a: [4, 0, 5, 0], f: 'A1:A2*2' }, { k: 'ins', s: 0, axis: 'row', at: 2, n: 2 }, { k: 'undo' }, { k: 'fill', s: 0, a: [4, 8, 6, 10], dir: 'down' }, { k: 'redo' }]).ok).toBe(true)
    expect(runLockstep([{ k: 'cse', s: 0, a: [10, 5, 11, 5], f: 'F1:F2*2' }, { k: 'ins', s: 0, axis: 'row', at: 7, n: 2 }, { k: 'ins', s: 0, axis: 'row', at: 11, n: 2 }, { k: 'undo' }, { k: 'undo' }, { k: 'redo' }]).ok).toBe(true)
  })

  it(`"${CSE_CLASS_ID}": a sort with a header changes its body only; a paste covers one clip unless the destination tiles it`, () => {
    // seed 105006: the header row holds the array's anchor, the body part of it.
    expect(runLockstep([{ k: 'cse', s: 0, a: [4, 5, 5, 5], f: 'F1:F2*2' }, { k: 'sort', s: 0, a: [4, 5, 7, 6], keys: [{ col: 6 }], header: true }]).ok).toBe(true)
    // seed 103171: a 2x3 transposed clip pasted on G7:J9 covers G7:I8 only, part of the array G8:G9.
    expect(runLockstep([{ k: 'cse', s: 0, a: [8, 6, 9, 6], f: 'G1:G2*2' }, { k: 'del', s: 0, axis: 'row', at: 6, n: 1 }, { k: 'copy', s: 0, a: [1, 0, 3, 1], ts: -1, d: [6, 6, 8, 9], mode: 'all', transpose: true }]).ok).toBe(true)
    const side = newSide(LIVE)
    applyOp(side, { k: 'cse', s: 0, a: [4, 5, 5, 5], f: 'F1:F2*2' })
    const before = snapshot(side.wb)
    expect(cseRefusalBlocker({ k: 'sort', s: 0, a: [4, 5, 7, 6], keys: [{ col: 6 }], header: true }, before, before)).toBe(null)
    expect(cseRefusalBlocker({ k: 'sort', s: 0, a: [4, 5, 7, 6], keys: [{ col: 6 }] }, before, before)).not.toBe(null)
  })

  it('a single-row fill down copies the row above it: excused spill values there are provenance (seed 104347)', () => {
    const res = runLockstep([{ k: 'set', s: 0, r: 5, c: 5, v: '=SORT(H9:$I11)' }, { k: 'fill', s: 0, a: [8, 3, 8, 5], dir: 'down' }])
    expect(isMismatch(res)).toBe(false)
  })

  it('self-circularity sees SUMIF resizing its sum range and INDEX picking from an open-ended reference (seeds 108413, 103539)', () => {
    expect(runLockstep([{ k: 'set', s: 0, r: 5, c: 2, v: '=SUMIF($A$11:D15,"<>",A6:$B6)' }, { k: 'set', s: 0, r: 9, c: 2, v: '1' }, { k: 'set', s: 0, r: 14, c: 2, v: 'TRUE' }, { k: 'ins', s: 0, axis: 'row', at: 5, n: 1 }, { k: 'set', s: 0, r: 11, c: 2, v: '7' }]).ok).toBe(true)
    expect(runLockstep([{ k: 'set', s: 0, r: 4, c: 2, v: '=A6*MATCH(INDEX($D:$E,3),D5:D$5,0)' }]).ok).toBe(true)
  })

  it('a paste of empty text alone: v1 records no undo step, explained with the cells (seed 100350)', () => {
    const ops: Op[] = [{ k: 'set', s: 0, r: 2, c: 3, v: '=IFERROR("","err")' }, { k: 'copy', s: 0, a: [2, 3, 2, 4], ts: -1, d: [3, 2, 6, 5], mode: 'values' }]
    expect(runLockstep(ops).ok).toBe(true)
    // ...but not a history difference on its own (a paste of nothing).
    expect(runLockstep([{ k: 'copy', s: 0, a: [2, 3, 2, 4], ts: -1, d: [3, 2, 6, 5], mode: 'values' }]).ok).toBe(true)
  })

})
