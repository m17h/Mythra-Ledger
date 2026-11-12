/**
 * Cellar performance suite: the scenarios and operations from docs/PERFORMANCE_PLAN.md, measured
 * through the public core API and compared against the plan's targets.
 *
 *   npm run bench                200k rows x 20 cols (the plan's reference sheet)
 *   npm run bench -- --quick     40k rows
 *   npm run bench -- --status    40k rows, no xlsx, one warm run per op, nothing saved (run often)
 *   npm run bench -- --baseline  the frozen v1 core (combine with --quick)
 *
 * Measurement (bench version 2):
 *  - Every operation runs once COLD (first time in this state) and then a FIXED number of WARM
 *    repetitions (BENCH_REPS, default 5 for cheap ops; structural cycles 3, whole-sheet ops 2;
 *    BENCH_MAX_RUNS caps it). The table reports the warm median; the cold time, min / max, IQR and
 *    standard deviation are listed too, and the JSON keeps every raw sample.
 *  - Validation runs OUTSIDE the timed regions: after every operation all rows of the sheet are
 *    checked against their formulas (validate.ts checkRelations, final totals included), undo must
 *    restore the exact pre-op values (fingerprint of every used cell) and redo the post-op values.
 *    Any validation failure or thrown error fails the suite (the table still prints).
 *  - Memory rows report the V8 heap, external memory (of which ArrayBuffers) and RSS separately;
 *    the io-host XML workers' heap is reported with BENCH_IO_POOL=1.
 *  - Saves: the app path (fresh mirror), then a persistent save session (one mirror + io-host state):
 *    first save, unchanged resave, and a save after a one-block edit.
 *
 * xlsx rows: "xlsx export" / "xlsx import + engine" are the paths the app uses (live core: io-host
 * background save and the fast importer, see appIo.ts). The "(classic)" rows are the ExcelJS
 * exportXlsx / importXlsx — on the v1 core the only path, hence v1's app path in the "v1" column.
 *
 * Env: BENCH_ROWS, BENCH_SCENARIOS=perf,mixed, BENCH_SKIP_IO=1, BENCH_ONLY_IO=1, BENCH_IO_POOL=1,
 * BENCH_CORE=ref, BENCH_MAX_RUNS, BENCH_REPS, BENCH_NO_SAVE=1 (bench/perf/run.mjs sets these),
 * plus the engine's CELLAR_GROUPS / CELLAR_GROUP_MIN (recorded in the output).
 * Output: a table on stdout plus bench/results/<timestamp>-<rows>-<core>[-groups].json and .md;
 * the "v1" column is the latest v1 baseline run with the same row count.
 */
import { execSync } from 'node:child_process'
import { mkdirSync, readdirSync, readFileSync, writeFileSync } from 'node:fs'
import { cpus, release, totalmem } from 'node:os'
import { resolve } from 'node:path'
import { afterAll, describe, expect, it } from 'vitest'
import { loadCore, type Core, type CoreName } from './core'
import type { Workbook } from '../../src/core/model/workbook'
import { selectionStats } from '../../src/renderer/src/statusbar/selectionStats'
import { build, type Built, type ScenarioName } from './scenarios'
import { TARGETS } from './targets'
import { appOpen, appSave, appSaveSession } from './appIo'
import { checkRelations, fingerprint, sameFingerprint, type Check, type Fingerprint } from './validate'

const BENCH_VERSION = 2
const ROWS = Number(process.env.BENCH_ROWS ?? 200_000)
const SCENARIOS = (process.env.BENCH_SCENARIOS ?? 'perf,mixed').split(',').map((s) => s.trim()) as ScenarioName[]
const SKIP_IO = process.env.BENCH_SKIP_IO === '1'
const ONLY_IO = process.env.BENCH_ONLY_IO === '1'
const MAX_RUNS = Number(process.env.BENCH_MAX_RUNS ?? 99)
const REPS = Number(process.env.BENCH_REPS ?? 5)
const SAVE = process.env.BENCH_NO_SAVE !== '1'
const CORE: CoreName = process.env.BENCH_CORE === 'ref' ? 'ref' : 'live'
const RESULTS_DIR = resolve(import.meta.dirname, '../results')
const MAX_ROWS = 1_048_576
const MAX_COLS = 16_384

interface Stats {
  /** Warm median (the reported number). */
  ms: number
  coldMs: number
  min: number
  max: number
  iqr: number
  sd: number
  samples: number[]
}

interface Result {
  scenario: ScenarioName
  op: string
  ms?: number
  engineMs?: number
  stats?: Stats
  heapMB?: number
  externalMB?: number
  arrayBuffersMB?: number
  rssMB?: number
  workerMB?: number
  peakHeapMB?: number
  runs?: number
  note?: string
  error?: string
}

const results: Result[] = []
/** Validation failures and operational errors: any fails the suite. */
const failures: string[] = []
const startedAt = new Date()

const gc = () => (globalThis as { gc?: () => void }).gc?.()
const mem = () => {
  gc()
  gc()
  const m = process.memoryUsage()
  return { heap: m.heapUsed / 2 ** 20, external: m.external / 2 ** 20, arrayBuffers: m.arrayBuffers / 2 ** 20, rss: m.rss / 2 ** 20 }
}
const quantile = (s: number[], q: number) => {
  if (!s.length) return NaN
  const x = (s.length - 1) * q, lo = Math.floor(x), hi = Math.ceil(x)
  return s[lo] + (s[hi] - s[lo]) * (x - lo)
}
function stats(cold: number, warm: number[]): Stats {
  const s = [...(warm.length ? warm : [cold])].sort((a, b) => a - b)
  const mean = s.reduce((a, b) => a + b, 0) / s.length
  const sd = Math.sqrt(s.reduce((a, b) => a + (b - mean) ** 2, 0) / s.length)
  return { ms: quantile(s, 0.5), coldMs: cold, min: s[0], max: s[s.length - 1], iqr: quantile(s, 0.75) - quantile(s, 0.25), sd, samples: [cold, ...warm] }
}

/** Accumulates time spent inside wb.engine.onChange. */
function instrument(wb: Workbook): () => number {
  const engine = wb.engine!
  const orig = engine.onChange.bind(engine)
  let acc = 0
  engine.onChange = (cs) => {
    const t0 = performance.now()
    try {
      orig(cs)
    } finally {
      acc += performance.now() - t0
    }
  }
  return () => {
    const x = acc
    acc = 0
    return x
  }
}

function log(r: Result): void {
  results.push(r)
  const ms = r.ms !== undefined ? `${r.ms.toFixed(1)} ms` : ''
  const cold = r.stats ? ` (cold ${r.stats.coldMs.toFixed(1)}, ${r.stats.min.toFixed(1)}–${r.stats.max.toFixed(1)})` : ''
  const eng = r.engineMs !== undefined ? ` (engine ${r.engineMs.toFixed(1)} ms)` : ''
  const m = r.heapMB !== undefined ? ` heap ${r.heapMB.toFixed(0)} MB, external ${r.externalMB?.toFixed(0)} (ArrayBuffers ${r.arrayBuffersMB?.toFixed(0)}), RSS ${r.rssMB?.toFixed(0)}` : ''
  const peak = r.peakHeapMB !== undefined ? ` peak +${r.peakHeapMB.toFixed(0)} MB` : ''
  console.log(`[bench] ${r.scenario.padEnd(5)} ${r.op.padEnd(40)} ${ms}${cold}${eng}${m}${peak}${r.error ? ' ERROR ' + r.error : ''}`)
}

function failed(scenario: ScenarioName, op: string, what: string): void {
  failures.push(`${scenario} / ${op}: ${what}`)
  console.log(`[bench] ${scenario.padEnd(5)} ${op.padEnd(40)} VALIDATION FAILED: ${what}`)
}

interface Ctx {
  b: Built
  name: ScenarioName
  engineTime: () => number
  /** Current data row count (inserts / deletes are undone before the next op). */
  rows: number
  /** Values of the current committed state (restoration target). */
  base: Fingerprint
}

const warmReps = (n: number) => Math.max(0, Math.min(n, MAX_RUNS))

/** Untimed validation of the state after an op: every row against its formulas, plus op checks. */
function validate(ctx: Ctx, op: string, rowsNow: number, check: Check = {}, more?: () => string | null): void {
  const err = checkRelations(ctx.b, ctx.name, rowsNow, check) ?? more?.() ?? null
  if (err) failed(ctx.name, op, err)
}

/**
 * Time an operation that is undone between repetitions: one cold run, then `reps` warm runs, each
 * followed (untimed) by validation of the result and an undo that must restore the exact state.
 */
function measure(ctx: Ctx, op: string, fn: (i: number) => void, opts: { reps?: number; undo?: boolean; noEngine?: boolean; check?: Check } = {}): void {
  const wb = ctx.b.wb
  const reps = warmReps(opts.reps ?? REPS)
  const times: number[] = []
  const eng: number[] = []
  try {
    for (let i = 0; i <= reps; i++) {
      ctx.engineTime()
      const t0 = performance.now()
      fn(i)
      times.push(performance.now() - t0)
      eng.push(ctx.engineTime())
      if (i === 0 || i === reps) validate(ctx, op, ctx.rows, opts.check)
      if (opts.undo !== false) {
        wb.undo()
        if (i === 0 || i === reps) {
          const d = sameFingerprint(fingerprint(ctx.b, ctx.rows), ctx.base)
          if (d) failed(ctx.name, op, `undo did not restore the state: ${d}`)
        }
      }
    }
    const st = stats(times[0], times.slice(1))
    log({ scenario: ctx.name, op, ms: st.ms, stats: st, ...(opts.noEngine ? {} : { engineMs: quantile([...eng.slice(1)].sort((a, b) => a - b), 0.5) || eng[0] }), runs: times.length })
  } catch (e) {
    log({ scenario: ctx.name, op, error: e instanceof Error ? e.message : String(e) })
    failures.push(`${ctx.name} / ${op}: threw ${e instanceof Error ? e.message : String(e)}`)
  }
}

/**
 * An undoable op, its undo and its redo (one cold + `reps` warm cycles; an untimed undo restores the
 * original state after each). Validated untimed: the op's result (all rows + `more`), undo = the
 * exact pre-op values, redo = the exact post-op values.
 */
function cycle(ctx: Ctx, op: string, fn: () => void, opts: { reps?: number; rowsAfter?: number; more?: () => string | null; check?: Check; relations?: boolean } = {}): void {
  const wb = ctx.b.wb
  const reps = warmReps(opts.reps ?? 3)
  const rowsAfter = opts.rowsAfter ?? ctx.rows
  const t = { op: [] as number[], undo: [] as number[], redo: [] as number[] }
  const e = { op: [] as number[], undo: [] as number[], redo: [] as number[] }
  const timed = (k: 'op' | 'undo' | 'redo', f: () => void) => {
    ctx.engineTime()
    const t0 = performance.now()
    f()
    t[k].push(performance.now() - t0)
    e[k].push(ctx.engineTime())
  }
  try {
    for (let i = 0; i <= reps; i++) {
      const check = i === 0 || i === reps
      timed('op', fn)
      let after: Fingerprint | null = null
      if (check) {
        if (opts.relations === false) {
          const err = opts.more?.()
          if (err) failed(ctx.name, op, err)
        } else validate(ctx, op, Math.max(ctx.rows, rowsAfter), opts.check, opts.more)
        after = fingerprint(ctx.b, Math.max(ctx.rows, rowsAfter))
      }
      timed('undo', () => wb.undo())
      if (check) {
        const d = sameFingerprint(fingerprint(ctx.b, ctx.rows), ctx.base)
        if (d) failed(ctx.name, `${op}: undo`, `did not restore the state: ${d}`)
      }
      timed('redo', () => wb.redo())
      if (check && after) {
        const d = sameFingerprint(fingerprint(ctx.b, Math.max(ctx.rows, rowsAfter)), after)
        if (d) failed(ctx.name, `${op}: redo`, `did not reproduce the op's result: ${d}`)
      }
      wb.undo()
    }
    for (const k of ['op', 'undo', 'redo'] as const) {
      const st = stats(t[k][0], t[k].slice(1))
      const es = [...e[k].slice(1)].sort((a, b) => a - b)
      log({ scenario: ctx.name, op: k === 'op' ? op : `${op}: ${k}`, ms: st.ms, stats: st, engineMs: es.length ? quantile(es, 0.5) : e[k][0], runs: t[k].length })
    }
    const d = sameFingerprint(fingerprint(ctx.b, ctx.rows), ctx.base)
    if (d) failed(ctx.name, op, `state after the cycles differs from before: ${d}`)
  } catch (err) {
    log({ scenario: ctx.name, op, error: err instanceof Error ? err.message : String(err) })
    failures.push(`${ctx.name} / ${op}: threw ${err instanceof Error ? err.message : String(err)}`)
  }
}

async function withPeak<T>(fn: () => Promise<T>): Promise<{ value: T; ms: number; peakMB: number }> {
  const base = mem().heap
  let peak = process.memoryUsage().heapUsed
  const iv = setInterval(() => (peak = Math.max(peak, process.memoryUsage().heapUsed)), 2)
  const t0 = performance.now()
  try {
    const value = await fn()
    const ms = performance.now() - t0
    peak = Math.max(peak, process.memoryUsage().heapUsed)
    return { value, ms, peakMB: peak / 2 ** 20 - base }
  } finally {
    clearInterval(iv)
  }
}

function memRow(name: ScenarioName, op: string, base: ReturnType<typeof mem>, note?: string): void {
  const m = mem()
  log({ scenario: name, op, heapMB: m.heap - base.heap, externalMB: m.external - base.external, arrayBuffersMB: m.arrayBuffers - base.arrayBuffers, rssMB: m.rss - base.rss, ...(note ? { note } : {}) })
}

async function runScenario(core: Core, name: ScenarioName): Promise<void> {
  const { createEngine } = core
  const base = mem()
  let t0 = performance.now()
  const b = build(core, name, ROWS)
  log({ scenario: name, op: 'build model', ms: performance.now() - t0 })
  memRow(name, 'memory model', base)
  t0 = performance.now()
  createEngine(b.wb)
  log({ scenario: name, op: 'engine rebuild (createEngine)', ms: performance.now() - t0 })
  memRow(name, 'memory model+engine', base)
  const ctx: Ctx = { b, name, engineTime: instrument(b.wb), rows: ROWS + (name === 'mixed' ? 1 : 0), base: null as unknown as Fingerprint }
  validate(ctx, 'initial state', ctx.rows)
  ctx.base = fingerprint(b, ctx.rows)
  if (!ONLY_IO) runOps(ctx, core)
  if (!SKIP_IO) await runIo(core, ctx)
}

function runOps(ctx: Ctx, core: Core): void {
  const { cmd, fillDown } = core
  const { b, name } = ctx
  const { wb, sid } = b
  const rows = ROWS
  const sheet = wb.getSheet(sid)!

  measure(ctx, 'full recalc', () => wb.engine!.recalculate(true), { noEngine: true, undo: false })
  measure(ctx, 'edit feeding the chain', (i) => cmd.setCellInput(wb, sid, 0, 0, String(1000 + i)))
  if (b.lookupId) {
    const lk = b.lookupId
    measure(ctx, 'edit lookup table', (i) => cmd.setCellInput(wb, lk, 499, 1, String(7 + i)))
  }
  measure(ctx, 'edit unrelated cell', (i) => cmd.setCellInput(wb, sid, rows + 5, 25, String(i)))
  // Typing a value + Enter in the 800k-formula sheet (must stay within one frame): a data cell in
  // the middle (feeds row formulas and the running total below it) and a data cell without
  // formula dependents.
  const typeRow = rows >> 1
  measure(ctx, 'type value + Enter (mid-sheet data cell)', (i) => cmd.setCellInput(wb, sid, typeRow, 0, String(300 + i)))
  measure(ctx, 'type value + Enter (cell without dependents)', (i) => cmd.setCellInput(wb, sid, typeRow, 10, String(300 + i)))

  const mid = rows >> 1
  const blankRow = (r: number) => () => (Array.from({ length: 20 }, (_, c) => sheet.getValue(r, c)).some((v) => v !== null && v !== undefined) ? `row ${r + 1} is not blank after the insert` : null)
  cycle(ctx, 'insert row top', () => cmd.insertRows(wb, sid, 0, 1), { rowsAfter: ctx.rows + 1, more: blankRow(0) })
  cycle(ctx, 'insert row middle', () => cmd.insertRows(wb, sid, mid, 1), { rowsAfter: ctx.rows + 1, more: blankRow(mid) })
  // Deleting a row removes the cell the next running-total formula reads: #REF! from there down.
  cycle(ctx, 'delete row top', () => cmd.deleteRows(wb, sid, 0, 1), { check: { chain: { refFrom: 0 } } })
  cycle(ctx, 'delete row middle', () => cmd.deleteRows(wb, sid, mid, 1), { check: { chain: { refFrom: mid } } })
  // Inserting column C shifts C:T one column right: compare with the pre-op values, shifted.
  const shifted = (from: Fingerprint, at: number) => () => {
    for (let r = 0; r < ctx.rows; r++) {
      if (sheet.getValue(r, at) !== null) return `column ${at + 1} not blank at row ${r + 1}`
      for (let c = 0; c < 21; c++) {
        const was = from.nums[r * from.cols + c], now = sheet.getValue(r, c < at ? c : c + 1)
        const ok = Number.isNaN(was) ? (from.other.get(r * from.cols + c) ?? null) === (now === null || now === undefined ? null : JSON.stringify(now)) : now === was || (typeof now === 'number' && Math.abs(now - was) <= 1e-9 * Math.max(1, Math.abs(was)))
        if (!ok) return `R${r + 1}C${c + 1} after the insert: ${JSON.stringify(now)} != ${was}`
      }
    }
    return null
  }
  cycle(ctx, 'insert column', () => cmd.insertCols(wb, sid, 2, 1), { reps: 1, relations: false, more: shifted(ctx.base, 2) })

  // Cut a 1000 x 20 block to columns W:AP: the destination holds the source's values, the source
  // rows are blank (checkRelations skips them) and every other value is unchanged.
  const block = { start: { row: 1000, col: 0 }, end: { row: 1999, col: 19 } }
  const before = ctx.base
  cycle(ctx, 'cut/paste 1000x20', () => cmd.moveRange(wb, sid, block, sid, { row: 1000, col: 22 }), {
    reps: 1,
    relations: false,
    // Every value moved with its cell; the source is blank; everything else is unchanged (the
    // formulas below the block read the moved cells), except the mixed totals row: its ranges no
    // longer contain the moved cells (Excel adjusts references to moved cells, not ranges around them).
    more: () => {
      const now = fingerprint(ctx.b, ctx.rows)
      if (name === 'mixed') {
        for (let c = 0; c < 20; c++) {
          let sum = 0
          for (let r = 0; r < ROWS; r++) {
            const v = sheet.getValue(r, c)
            if (typeof v === 'number') sum += v
          }
          const t = sheet.getValue(ROWS, c)
          if (c !== 18 && !(typeof t === 'number' && Math.abs(t - sum) <= 1e-9 * Math.max(1, Math.abs(sum)))) return `totals row col ${c + 1}: ${JSON.stringify(t)} != ${sum}`
        }
      }
      for (let r = 0; r < before.rows; r++)
        for (let c = 0; c < before.cols; c++) {
          if (name === 'mixed' && r === ROWS) continue
          const inSrc = r >= 1000 && r < 2000 && c < 20, inDst = r >= 1000 && r < 2000 && c >= 22 && c < 42
          const fromIdx = inDst ? r * before.cols + (c - 22) : r * before.cols + c
          const want = inSrc ? NaN : before.nums[fromIdx], got = now.nums[r * now.cols + c]
          const wantOther = inSrc ? undefined : before.other.get(fromIdx), gotOther = now.other.get(r * now.cols + c)
          const ok = Number.isNaN(want) ? Number.isNaN(got) && wantOther === gotOther : got === want || Math.abs(got - want) <= 1e-9 * Math.max(1, Math.abs(want))
          if (!ok) return `after the cut R${r + 1}C${c + 1}: ${Number.isNaN(got) ? gotOther ?? 'blank' : got} != ${Number.isNaN(want) ? wantOther ?? 'blank' : want}`
        }
      return null
    }
  })

  cmd.setCellInput(wb, sid, 0, 20, '=A1*3')
  ctx.base = fingerprint(b, ctx.rows)
  const u = { extra: (row: (c: number) => unknown, r: number) => (row(20) !== (row(0) as number) * 3 ? `row ${r + 1}: U ${row(20)} != 3A` : null) }
  cycle(ctx, 'fill down 1 col', () => fillDown(wb, sid, { start: { row: 0, col: 20 }, end: { row: rows - 1, col: 20 } }), { reps: 1, check: u })
  wb.undo()
  ctx.base = fingerprint(b, ctx.rows)

  // The sort moves the relative running-total formulas with their rows: the chain itself breaks
  // (as in Excel); every row's own formulas still hold.
  cycle(ctx, 'sort all rows', () => cmd.sortRange(wb, sid, { start: { row: 0, col: 0 }, end: { row: rows - 1, col: 19 } }, [{ col: 1, descending: true }]), {
    reps: 1,
    check: { chain: 'skip' },
    more: () => {
      for (let r = 1; r < rows; r++) if ((sheet.getValue(r, 1) as number) > (sheet.getValue(r - 1, 1) as number)) return `column B not descending at row ${r + 1}`
      return null
    }
  })

  const all = [{ start: { row: 0, col: 0 }, end: { row: MAX_ROWS - 1, col: MAX_COLS - 1 } }]
  measure(ctx, 'select-all stats', () => void selectionStats(sheet, all), { noEngine: true, undo: false })
  const d = sameFingerprint(fingerprint(b, ctx.rows), ctx.base)
  if (d) failed(name, 'all ops', `final state differs from the initial state: ${d}`)
}

async function runIo(core: Core, ctx: Ctx): Promise<void> {
  const { createEngine, exportXlsx, importXlsx } = core
  const { name } = ctx
  const wb = ctx.b.wb
  const fail = (op: string, e: unknown) => {
    log({ scenario: name, op, error: e instanceof Error ? e.message : String(e) })
    failures.push(`${name} / ${op}: threw ${e instanceof Error ? e.message : String(e)}`)
  }
  const roundTrip = (w: Workbook, op: string) => {
    const cells = (x: Workbook) => x.sheets.map((s) => `${s.name}:${s.cells.size}`).join(',')
    if (cells(w) !== cells(wb)) return failed(name, op, `round trip lost cells: ${cells(wb)} -> ${cells(w)}`)
    // Every row near each 4096-row block boundary, the first and last rows, and a stride over the rest.
    const probe = new Set<number>([0, 1, ROWS - 1, ROWS, ROWS + 1])
    for (let k = 4096; k < ROWS + 4096; k += 4096) for (let d = -2; d <= 1; d++) probe.add(k + d)
    for (let r = 0; r < ROWS; r += 997) probe.add(r)
    for (const [i, s] of wb.sheets.entries())
      for (const r of probe)
        for (let c = 0; c < 21; c++)
          if (JSON.stringify(s.getValue(r, c)) !== JSON.stringify(w.sheets[i]?.getValue(r, c))) return failed(name, op, `round trip changed ${s.name}!R${r + 1}C${c + 1}: ${JSON.stringify(s.getValue(r, c))} -> ${JSON.stringify(w.sheets[i]?.getValue(r, c))}`)
  }
  // The app's own path (live core only).
  if (core.name === 'live') {
    try {
      const save = await withPeak(() => appSave(wb))
      const v = save.value
      log({ scenario: name, op: 'xlsx export', ms: save.ms, peakHeapMB: save.peakMB,
        note: `io-host save, ${v.lean ? 'lean writer' : 'exportXlsxParts'}, XML ${v.renderer}; UI snapshot ${v.snapshotMs.toFixed(0)} ms + renderer async ${v.rendererMs.toFixed(0)} ms + io-host ${v.hostMs.toFixed(0)} ms; ${(v.bytes.byteLength / 2 ** 20).toFixed(1)} MB` })
      const open = await withPeak(() => appOpen(v.bytes))
      const o = open.value
      roundTrip(o.wb, 'xlsx import + engine')
      log({ scenario: name, op: 'xlsx import (parse)', ms: o.parseMs, peakHeapMB: open.peakMB, note: `importXlsxFast, inline scan; first screen ${o.firstScreenMs.toFixed(0)} ms; round trip checked` })
      log({ scenario: name, op: 'xlsx import + engine', ms: open.ms, note: `fast path; engine ${o.engineMs.toFixed(0)} ms` })
    } catch (e) {
      fail('xlsx (app path)', e)
    }
    gc()
    // A persistent session: first save, unchanged resave, save after editing one cell (one block).
    try {
      const session = await appSaveSession(wb)
      try {
        const first = await session.save()
        log({ scenario: name, op: 'save session: first save', ms: first.snapshotMs + first.rendererMs + first.hostMs, note: `snapshot ${first.snapshotMs.toFixed(0)} + renderer ${first.rendererMs.toFixed(0)} + io-host ${first.hostMs.toFixed(0)} ms; ${first.blocks} blocks` })
        const again = await session.save()
        log({ scenario: name, op: 'unchanged resave', ms: again.snapshotMs + again.rendererMs + again.hostMs, note: `snapshot ${again.snapshotMs.toFixed(1)} + renderer ${again.rendererMs.toFixed(1)} + io-host ${again.hostMs.toFixed(0)} ms; ${again.reused}/${again.blocks} blocks reused` })
        const r = Math.min(ROWS - 1, 5000)
        core.cmd.setCellInput(wb, ctx.b.sid, r, 5, '777')
        const edited = await session.save()
        log({ scenario: name, op: 'save after a one-block edit', ms: edited.snapshotMs + edited.rendererMs + edited.hostMs, note: `snapshot ${edited.snapshotMs.toFixed(1)} + renderer ${edited.rendererMs.toFixed(1)} + io-host ${edited.hostMs.toFixed(0)} ms; ${edited.reused}/${edited.blocks} blocks reused` })
        const worker = await session.workerHeapMB()
        if (worker !== undefined) log({ scenario: name, op: 'memory io-host XML workers', heapMB: worker, note: 'V8 heap used by the pool workers' })
        const back = await appOpen(edited.bytes)
        roundTrip(back.wb, 'save after a one-block edit')
        if (back.wb.sheets[0].getValue(r, 5) !== 777) failed(name, 'save after a one-block edit', `reopened R${r + 1}C6 = ${JSON.stringify(back.wb.sheets[0].getValue(r, 5))}, expected 777`)
        wb.undo()
      } finally {
        await session.close()
      }
    } catch (e) {
      fail('save session', e)
    }
    gc()
  }
  // Classic ExcelJS round trip (v1's only path).
  try {
    const exp = await withPeak(() => exportXlsx(wb))
    log({ scenario: name, op: 'xlsx export (classic)', ms: exp.ms, peakHeapMB: exp.peakMB, note: `exportXlsx; ${(exp.value.byteLength / 2 ** 20).toFixed(1)} MB file` })
    const bytes = exp.value
    const imp = await withPeak(() => importXlsx(bytes))
    log({ scenario: name, op: 'xlsx import (parse, classic)', ms: imp.ms, peakHeapMB: imp.peakMB })
    const t0 = performance.now()
    createEngine(imp.value)
    const engMs = performance.now() - t0
    roundTrip(imp.value, 'xlsx import + engine (classic)')
    log({ scenario: name, op: 'xlsx import + engine (classic)', ms: imp.ms + engMs, note: `importXlsx; engine ${engMs.toFixed(0)} ms` })
  } catch (e) {
    fail('xlsx (classic)', e)
  }
}

// ---------------------------------------------------------------------------------------------
// Report
// ---------------------------------------------------------------------------------------------

function verdict(r: Result): { target: string; status: string } {
  const t = TARGETS[r.op]
  if (!t) return { target: '—', status: '' }
  const v = t.metric === 'heapMB' ? r.heapMB : t.metric === 'engineMs' ? r.engineMs : r.ms
  if (v === undefined) return { target: `≤ ${t.limit} ${t.unit}`, status: '❌' }
  return { target: `≤ ${t.limit} ${t.unit}${t.metric === 'engineMs' ? ' (engine)' : ''}`, status: v <= t.limit ? '✅' : '❌' }
}

function previousRun(): Map<string, Result> | null {
  try {
    const files = readdirSync(RESULTS_DIR).filter((f) => f.endsWith(`-${ROWS}-ref.json`)).sort()
    const last = files[files.length - 1]
    if (!last) return null
    const prev = JSON.parse(readFileSync(resolve(RESULTS_DIR, last), 'utf8')) as { results: Result[] }
    return new Map(prev.results.map((r) => [`${r.scenario}|${r.op}`, r]))
  } catch {
    return null
  }
}

/** The v1 row for `r`: same op, else its classic counterpart (v1's app path) or the pre-split name. */
function prevFor(prev: Map<string, Result> | null, r: Result): Result | undefined {
  if (!prev) return undefined
  const k = (op: string) => prev.get(`${r.scenario}|${op}`)
  const classic = r.op.startsWith('xlsx import (parse') ? 'xlsx import (parse, classic)' : `${r.op} (classic)`
  const legacy = r.op === 'xlsx import (parse, classic)' ? 'xlsx import (parse)' : r.op.replace(' (classic)', '')
  return k(r.op) ?? k(classic) ?? k(legacy)
}

function fmt(n: number | undefined, d = 1): string {
  if (n === undefined || Number.isNaN(n)) return ''
  return n >= 100 ? n.toFixed(0) : n.toFixed(d)
}

async function engineFlags(): Promise<Record<string, unknown>> {
  if (CORE === 'ref') return { core: 'v1' }
  try {
    const m = (await import('../../src/core/engine/engine')) as { engineFlags?: Record<string, unknown> }
    return { ...(m.engineFlags ?? {}) }
  } catch {
    return {}
  }
}

async function report(): Promise<void> {
  if (!results.length) return
  const prev = previousRun()
  const git = (c: string) => {
    try {
      return execSync(`git ${c}`, { cwd: resolve(import.meta.dirname, '../..'), stdio: ['ignore', 'pipe', 'ignore'] }).toString().trim()
    } catch {
      return ''
    }
  }
  const flags = await engineFlags()
  const meta = {
    benchVersion: BENCH_VERSION,
    timestamp: startedAt.toISOString(),
    core: CORE,
    rows: ROWS,
    cols: 20,
    engineFlags: flags,
    reps: REPS,
    maxRuns: MAX_RUNS,
    ioPool: process.env.BENCH_IO_POOL === '1',
    env: Object.fromEntries(Object.entries(process.env).filter(([k]) => k.startsWith('CELLAR_') || k.startsWith('BENCH_'))),
    commit: git('rev-parse --short HEAD'),
    dirty: git('status --porcelain -- src') !== '',
    node: process.version,
    v8: process.versions.v8,
    platform: `${process.platform} ${process.arch} ${release()}`,
    cpu: cpus()[0]?.model ?? '',
    cores: cpus().length,
    memGB: Math.round(totalmem() / 2 ** 30),
    failures
  }
  const header = `| Scenario | Operation | ms (warm median) | cold ms | min–max (IQR) | engine ms | memory MB | target | | v1 ms |`
  const lines = [
    `# Cellar perf — ${CORE === 'ref' ? 'v1 baseline (frozen reference core)' : 'live core'} — ${ROWS.toLocaleString('en-US')} rows × 20 cols (${meta.timestamp})`,
    ``,
    `bench v${BENCH_VERSION} · engine flags ${JSON.stringify(flags)} · reps ${REPS} warm (+1 cold) · commit ${meta.commit}${meta.dirty ? ' (+ uncommitted src changes)' : ''} · node ${meta.node} · ${meta.platform} · ${meta.cpu} × ${meta.cores} · ${meta.memGB} GB` +
      (ROWS !== 200_000 ? ` · targets are for 200k rows` : ''),
    ``,
    failures.length ? `**${failures.length} validation failure(s):** ${failures.slice(0, 5).join('; ')}` : `All results validated (every row; undo / redo restoration).`,
    ``,
    header,
    `|---|---|---:|---:|---|---:|---|---|---|---:|`
  ]
  for (const r of results) {
    const v = verdict(r)
    const p = prevFor(prev, r)
    const memory =
      r.heapMB !== undefined
        ? `heap ${fmt(r.heapMB, 0)}${r.externalMB !== undefined ? `, ext ${fmt(r.externalMB, 0)} (AB ${fmt(r.arrayBuffersMB, 0)}), RSS ${fmt(r.rssMB, 0)}` : ''}`
        : r.peakHeapMB !== undefined
          ? `peak +${fmt(r.peakHeapMB, 0)}`
          : ''
    const ms = r.error ? `error: ${r.error.slice(0, 60)}` : fmt(r.ms)
    const spread = r.stats && r.stats.samples.length > 1 ? `${fmt(r.stats.min)}–${fmt(r.stats.max)} (${fmt(r.stats.iqr)})` : ''
    lines.push(`| ${r.scenario} | ${r.op}${r.note ? ` (${r.note})` : ''} | ${ms} | ${r.stats ? fmt(r.stats.coldMs) : ''} | ${spread} | ${fmt(r.engineMs)} | ${memory} | ${v.target} | ${v.status} | ${p ? fmt(p.ms ?? p.heapMB) : ''} |`)
  }
  const md = lines.join('\n')
  console.log('\n' + md + '\n')
  if (!SAVE) return
  mkdirSync(RESULTS_DIR, { recursive: true })
  const stamp = meta.timestamp.replace(/[:.]/g, '-')
  const tag = CORE === 'live' && flags.groups ? `-groups${flags.groupMin}` : ''
  const file = resolve(RESULTS_DIR, `${stamp}-${ROWS}-${CORE}${tag}`)
  writeFileSync(file + '.json', JSON.stringify({ ...meta, targets: TARGETS, results: results.map((r) => ({ ...r, ...verdict(r) })) }, null, 2))
  writeFileSync(file + '.md', md + '\n')
  console.log(`[bench] wrote ${file}.json`)
}

describe(`perf suite (${ROWS} rows, ${CORE} core)`, () => {
  afterAll(report)
  for (const name of SCENARIOS) {
    it(`scenario ${name}`, async () => {
      const before = failures.length
      await runScenario(await loadCore(CORE), name)
      gc()
      expect(failures.slice(before), 'validation failures / operational errors').toEqual([])
    })
  }
})
