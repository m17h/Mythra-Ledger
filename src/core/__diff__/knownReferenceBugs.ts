/**
 * KNOWN_REFERENCE_BUGS — places where the frozen v1 core (src/reference/v1/core) is WRONG (or where
 * Cellar deliberately changed a design rule), so a difference there must not fail the
 * differential suite. Every entry is approved by the lead.
 *
 * Rules for an entry:
 *  - `repro` is a minimal op sequence that shows the difference; a self-check test asserts it still
 *    differs without the allowlist and is accepted with it, so stale entries are noticed.
 *  - `explanation` says what v1 does, what the correct (Excel / Cellar design) behaviour is.
 *  - `explains(ctx, diff)` must be NARROW: it decides for ONE difference whether this entry accounts
 *    for it (it may look at the whole step). Only cell values / spills are ever explained, never
 *    formula text, styles, sheet props, names, history or command outcomes.
 *
 * A step passes only if EVERY difference is explained by some entry (entries may combine on one
 * step); each entry that explained something counts as a hit for that step. Comparison continues;
 * but once a sequence has hit a known bug its cores have legitimately diverged, so the first later
 * step with an UNexplained difference ends the sequence as "diverged" (counted, not failed) instead
 * of failing — later states can no longer be checked against v1. Sequences that never hit a known
 * bug get no such leniency. The suite also fails when any entry's share of excused steps (or the
 * diverged share) grows past twice its recorded baseline (knownBugBaseline.ts).
 *
 * The entries share one model: a set of SEED formulas (per entry), their spill cells in either core,
 * and — transitively — every formula that references one of those cells ("affected" cells).
 */
import { REF, type WB } from './impl'
import { LINE_PATCHES, type Op } from './ops'
import { sameNumber, stableStyle, type DiffEntry, type Snapshot } from './snapshot'
import { cloneWorkbook } from './resync'
import { correctedEval, type RewriteContext } from './corrected'
// The FROZEN tokenizer: matching must not change when the live engine's internals do.
import { tokenize } from '../../reference/v1/core/engine/tokenizer'
import { mergeStyle } from '../../reference/v1/core/model/styles'
import type { CellStyle } from '../model'

export interface KnownBugContext {
  op: Op
  /** Every difference at this step (after order-ambiguity filtering). */
  diffs: DiffEntry[]
  ref: Snapshot
  live: Snapshot
  /** The reference workbook after the step (for used extents etc.; read only). */
  refWb: WB
  /** The live workbook after the step (read only). */
  liveWb?: WB
  /** Cells the LIVE engine flags as circular ("<sheetIndex>!<A1>"; see circularCells). */
  liveCircular?: Set<string>
  /** The reference's snapshot BEFORE this step. */
  refBefore?: Snapshot
  /** The live snapshot BEFORE this step. */
  liveBefore?: Snapshot
  /** This comparison follows a resync: both cores were just rebuilt from identical (live) data. */
  afterResync?: boolean
  /** After a resync: live's incremental result of this step (before both cores were rebuilt). */
  liveIncremental?: Snapshot
  /**
   * Cells ("<sheet>!<A1>") whose live values are legitimate though they differ from v1's: excused
   * provenance carried by the harness (pasted copies of excused values, order-ambiguous cells).
   * The corrected state (see trustFor) holds live's values there.
   */
  injected?: Set<string>
  /**
   * The row / column insert or delete this step applies: the op itself, or (set by the harness)
   * the band edit an undo reverses (as the opposite edit) or a redo re-applies. Undefined otherwise.
   */
  bandOp?: Op
}

export interface KnownReferenceBug {
  id: string
  explanation: string
  repro: Op[]
  /** The entry only applies right after a resync; its repro reaches one (self-check adapts). */
  afterResyncOnly?: boolean
  explains(ctx: KnownBugContext, diff: DiffEntry): boolean
}

/** Ids of the entries that together explain every difference of the step, or null. */
export function explainAll(bugs: KnownReferenceBug[], ctx: KnownBugContext): string[] | null {
  if (!ctx.diffs.length) return null
  const used = new Set<string>()
  for (const d of ctx.diffs) {
    const bug = bugs.find((b) => b.explains(ctx, d))
    if (!bug) return null
    used.add(bug.id)
  }
  return [...used]
}

/** Does `bug` alone explain every difference of the step? */
export const explainsEvery = (bug: KnownReferenceBug, ctx: KnownBugContext): boolean => !!ctx.diffs.length && ctx.diffs.every((d) => bug.explains(ctx, d))

/** A cell's value / spill (or the whole cell: group 3 absent) — never its formula or style. */
const CELL_VALUE_PATH = /^\$\.sheets\[(\d+)\]\.cells\.([A-Z]+\d+)(\.(?:v(?:\.error)?|sp(?:\.row|\.col)?))?$/
const colIndex = (letters: string) => [...letters].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1
const a1 = (row: number, col: number) => {
  let s = ''
  for (let c = col + 1; c > 0; c = Math.floor((c - 1) / 26)) s = String.fromCharCode(65 + ((c - 1) % 26)) + s
  return `${s}${row + 1}`
}
const parseA1 = (key: string): [number, number] => {
  const m = /^([A-Z]+)(\d+)$/.exec(key)!
  return [Number(m[2]) - 1, colIndex(m[1])]
}

type SnapCell = { v?: unknown; f?: string; sp?: { row: number; col: number } }

/**
 * Per snapshot (snapshots are never modified after they are taken): sheet index -> anchor
 * (row * 16384 + col) -> keys of the cells whose spill parent is that anchor, in the snapshot's
 * cell order. Built once per snapshot, so finding an anchor's spill cells does not scan the sheet
 * (O(formulas x cells) per step on 4096-row runs otherwise).
 */
const spillIndexes = new WeakMap<Snapshot, Map<number, Map<number, string[]>>>()

/** Keys of the cells of `snap`'s sheet `sheet` spilled from the anchor at (ar, ac) (snapshot cell order). */
function ownedCells(snap: Snapshot, sheet: number, ar: number, ac: number): readonly string[] {
  let ix = spillIndexes.get(snap)
  if (!ix) {
    ix = new Map()
    spillIndexes.set(snap, ix)
    snap.sheets.forEach((sh, i) => {
      const byAnchor = new Map<number, string[]>()
      for (const [k, c] of Object.entries(sh.cells)) {
        const sp = (c as SnapCell).sp
        if (!sp) continue
        const at = sp.row * (MAX_C + 1) + sp.col
        const list = byAnchor.get(at)
        if (list) list.push(k)
        else byAnchor.set(at, [k])
      }
      ix!.set(i, byAnchor)
    })
  }
  return ix.get(sheet)?.get(ar * (MAX_C + 1) + ac) ?? []
}

const MAX_R = 1_048_575
const MAX_C = 16_383

interface Rect {
  sheet: number
  r1: number
  c1: number
  r2: number
  c2: number
  /** 'cell' | 'range' | 'cols' | 'rows' (tokenizer kinds) | 'dynamic' (OFFSET / INDIRECT target). */
  kind: string
}

/** Defined-name formula visible from sheet `here`: sheet scope first, then workbook scope (Excel). */
const lookupName = (names: Map<string, string>, here: number, name: string) => names.get(`${here}|${name}`) ?? names.get(`|${name}`)

/** Name map for lookupName, from a workbook's defined names. */
function nameMap(wb: WB): Map<string, string> {
  const out = new Map<string, string>()
  for (const n of wb.names) {
    const i = n.scopeSheetId ? wb.sheets.findIndex((s) => s.id === n.scopeSheetId) : -1
    out.set(`${i >= 0 ? i : ''}|${n.name.toUpperCase()}`, n.formula)
  }
  return out
}

const resolveSheet = (name: string | undefined, here: number, sheets: { name: string }[]) =>
  name === undefined ? here : sheets.findIndex((s) => s.name.toLowerCase() === name.toLowerCase())

/** Range references of a formula (names expanded, OFFSET/INDIRECT targets when static). */
function formulaRects(formula: string, here: number, sheets: { name: string }[], names: Map<string, string>, depth = 0): Rect[] {
  const out: Rect[] = []
  for (const t of tokenize(formula)) {
    if (t.type === 'name' && depth < 2) {
      const f = lookupName(names, here, String(t.value ?? t.text).toUpperCase())
      if (f) out.push(...formulaRects(f, here, sheets, names, depth + 1))
      continue
    }
    if (t.type !== 'ref' || !t.ref || t.ref.kind === 'error') continue
    if (t.ref.sheet2 !== undefined) {
      // 3D reference (Sheet1:Sheet3!A1:C5): the same area on every sheet from the first to the last
      // named sheet, by tab position (Excel).
      const i1 = resolveSheet(t.ref.sheet, here, sheets), i2 = resolveSheet(t.ref.sheet2, here, sheets)
      if (i1 < 0 || i2 < 0) continue
      for (let s = Math.min(i1, i2); s <= Math.max(i1, i2); s++) {
        const rect = refRect({ ...t.ref, sheet: sheets[s].name, sheet2: undefined }, here, sheets)
        if (rect) out.push(rect)
      }
      continue
    }
    const rect = refRect(t.ref, here, sheets)
    if (rect) out.push(rect)
  }
  out.push(...dynamicRects(formula, here, sheets))
  return out
}

function refRect(ref: NonNullable<ReturnType<typeof tokenize>[number]['ref']>, here: number, sheets: { name: string }[]): Rect | null {
  const sheet = resolveSheet(ref.sheet, here, sheets)
  if (sheet < 0) return null
  const r1 = ref.kind === 'cols' ? 0 : Math.min(ref.r1, ref.r2), r2 = ref.kind === 'cols' ? MAX_R : Math.max(ref.r1, ref.r2)
  const c1 = ref.kind === 'rows' ? 0 : Math.min(ref.c1, ref.c2), c2 = ref.kind === 'rows' ? MAX_C : Math.max(ref.c1, ref.c2)
  return { sheet, r1, c1, r2, c2, kind: ref.kind }
}

/** Split the argument list that starts at index `i` (just after "FN("); null if unbalanced. */
function splitArgs(f: string, i: number): string[] | null {
  const args: string[] = []
  let depth = 0, start = i, inStr = false
  for (; i < f.length; i++) {
    const ch = f[i]
    if (inStr) {
      if (ch === '"') inStr = false
      continue
    }
    if (ch === '"') inStr = true
    else if (ch === '(') depth++
    else if (ch === ')') {
      if (depth === 0) {
        args.push(f.slice(start, i).trim())
        return args
      }
      depth--
    } else if (ch === ',' && depth === 0) {
      args.push(f.slice(start, i).trim())
      start = i + 1
    }
  }
  return null
}

const INT = /^-?\d+$/

/** The single plain reference that `text` consists of, as a rect (else null). */
function plainRef(text: string, here: number, sheets: { name: string }[]): Rect | null {
  const toks = tokenize(text)
  const t = toks[0]
  if (toks.length !== 1 || t.type !== 'ref' || !t.ref || t.ref.kind === 'error' || t.ref.sheet2) return null
  return refRect(t.ref, here, sheets)
}

/**
 * Fixed-size ranges produced at run time whose target is statically known: OFFSET(ref, n, m[, h, w])
 * with integer-literal arguments, and INDIRECT("<literal ref>"). Anything else is not modelled
 * (so its differences stay failures).
 */
function dynamicRects(formula: string, here: number, sheets: { name: string }[]): Rect[] {
  const out: Rect[] = []
  const re = /\b(OFFSET|INDIRECT)\(/gi
  for (let m = re.exec(formula); m; m = re.exec(formula)) {
    const args = splitArgs(formula, m.index + m[0].length)
    if (!args) continue
    let base: string
    let dr = 0, dc = 0
    let h: number | undefined, w: number | undefined
    if (m[1].toUpperCase() === 'INDIRECT') {
      const lit = /^"([^"]*)"$/.exec(args[0] ?? '')
      if (!lit || args.length > 1) continue
      base = lit[1]
    } else {
      if (args.length < 3 || args.length > 5 || !args.slice(1).every((a) => INT.test(a))) continue
      base = args[0]
      dr = Number(args[1])
      dc = Number(args[2])
      if (args[3] !== undefined) h = Number(args[3])
      if (args[4] !== undefined) w = Number(args[4])
    }
    const r = plainRef(base, here, sheets)
    if (!r || (r.kind !== 'cell' && r.kind !== 'range')) continue
    const r1 = r.r1 + dr, c1 = r.c1 + dc
    const hh = h ?? r.r2 - r.r1 + 1, ww = w ?? r.c2 - r.c1 + 1
    if (r1 < 0 || c1 < 0 || hh < 1 || ww < 1) continue
    out.push({ sheet: r.sheet, r1, c1, r2: r1 + hh - 1, c2: c1 + ww - 1, kind: 'dynamic' })
  }
  // SUMIF / AVERAGEIF(range, criteria, sum_range): Excel adds the cells of the RANGE's size and shape
  // from sum_range's top-left cell, whatever sum_range's own size (e.g. SUMIF(D6:F8,"<>",4:4) reads A4:C6).
  const ifs = /\b(SUMIF|AVERAGEIF)\(/gi
  for (let m = ifs.exec(formula); m; m = ifs.exec(formula)) {
    const args = splitArgs(formula, m.index + m[0].length)
    if (!args || args.length !== 3) continue
    const r = plainRef(args[0], here, sheets), s = plainRef(args[2], here, sheets)
    if (!r || !s || (r.r2 - r.r1 === s.r2 - s.r1 && r.c2 - r.c1 === s.c2 - s.c1)) continue
    out.push({ sheet: s.sheet, r1: s.r1, c1: s.c1, r2: Math.min(MAX_R, s.r1 + r.r2 - r.r1), c2: Math.min(MAX_C, s.c1 + r.c2 - r.c1), kind: 'dynamic' })
  }
  return out
}


// ---------------------------------------------------------------------------------------------
// Shared model: formulas of the step, seeds, closure
// ---------------------------------------------------------------------------------------------

interface FormulaInfo {
  id: string
  sheet: number
  text: string
  /**
   * Static references, statically known OFFSET / INDIRECT targets, and computed OFFSET / INDIRECT
   * targets RESOLVED by evaluating their arguments with each core's own engine (resolvedDynamic).
   * A target that cannot be resolved is not a reference: such a formula never matches.
   */
  rects: Rect[]
}

type Evaluator = { evaluate?: (f: string, sheetId: string, at: { row: number; col: number }) => unknown } | null

/**
 * Targets of OFFSET / INDIRECT calls whose target is NOT statically known (computed arguments,
 * e.g. INDIRECT("A"&B1) or OFFSET(A1,B2,0)): the arguments are evaluated at the formula's cell by
 * the reference engine and by the live engine (either core's target counts). OFFSET needs a plain
 * base reference and numeric arguments; INDIRECT a plain A1 reference text. Anything else is
 * unresolved and contributes nothing.
 */
function resolvedDynamic(ctx: KnownBugContext, text: string, sheet: number, row: number, col: number, sheets: { name: string }[]): Rect[] {
  const out: Rect[] = []
  const re = /\b(OFFSET|INDIRECT)\(/gi
  const engines: [Evaluator, WB | undefined][] = [[ctx.refWb.engine as Evaluator, ctx.refWb], [(ctx.liveWb?.engine ?? null) as Evaluator, ctx.liveWb]]
  const evalIn = (e: Evaluator, wb: WB | undefined, expr: string): unknown => {
    const id = wb?.sheets[sheet]?.id
    if (!e?.evaluate || !id) return undefined
    try {
      return e.evaluate(expr, id, { row, col })
    } catch {
      return undefined
    }
  }
  for (let m = re.exec(text); m; m = re.exec(text)) {
    const args = splitArgs(text, m.index + m[0].length)
    if (!args) continue
    const indirect = m[1].toUpperCase() === 'INDIRECT'
    if (indirect) {
      if (/^"[^"]*"$/.test(args[0] ?? '') && args.length === 1) continue // static (dynamicRects)
      if (args.length > 2 || (args.length === 2 && !/^(TRUE|1)$/i.test(args[1]))) continue
      for (const [e, wb] of engines) {
        const v = evalIn(e, wb, args[0])
        const r = typeof v === 'string' ? plainRef(v, sheet, sheets) : null
        if (r && r.kind !== 'cols' && r.kind !== 'rows') out.push({ ...r, kind: 'dynamic' })
      }
      continue
    }
    if (args.length < 3 || args.length > 5) continue
    if (args.slice(1).every((a) => INT.test(a))) continue // static (dynamicRects)
    const base = plainRef(args[0], sheet, sheets)
    if (!base || (base.kind !== 'cell' && base.kind !== 'range')) continue
    for (const [e, wb] of engines) {
      const n = args.slice(1).map((a) => {
        if (INT.test(a)) return Number(a)
        const v = evalIn(e, wb, a)
        return typeof v === 'number' && Number.isFinite(v) ? Math.trunc(v) : typeof v === 'boolean' ? Number(v) : NaN
      })
      if (n.some((x) => Number.isNaN(x))) continue
      const r1 = base.r1 + n[0], c1 = base.c1 + n[1]
      const hh = n[2] ?? base.r2 - base.r1 + 1, ww = n[3] ?? base.c2 - base.c1 + 1
      if (r1 < 0 || c1 < 0 || hh < 1 || ww < 1 || r1 + hh - 1 > MAX_R || c1 + ww - 1 > MAX_C) continue
      out.push({ sheet: base.sheet, r1, c1, r2: r1 + hh - 1, c2: c1 + ww - 1, kind: 'dynamic' })
    }
  }
  return out
}

interface StepModel {
  formulas: FormulaInfo[]
  sheets: { name: string }[]
  names: Map<string, string>
  affected: Map<string, Set<string>>
}

const models = new WeakMap<KnownBugContext, StepModel>()

function model(ctx: KnownBugContext): StepModel {
  let m = models.get(ctx)
  if (m) return m
  const names = nameMap(ctx.refWb)
  const sheets = ctx.ref.sheets.map((s) => ({ name: s.name }))
  const formulas: FormulaInfo[] = []
  const seen = new Set<string>()
  for (const snap of [ctx.ref, ctx.live]) {
    snap.sheets.forEach((s, i) => {
      for (const [key, raw] of Object.entries(s.cells)) {
        const f = (raw as SnapCell).f
        const id = `${i}!${key}`
        if (f === undefined || seen.has(id + '|' + f)) continue
        seen.add(id + '|' + f)
        const rects = formulaRects(f, i, sheets, names)
        if (/\b(?:OFFSET|INDIRECT)\(/i.test(f) || [...names.values()].some((n) => /\b(?:OFFSET|INDIRECT)\(/i.test(n))) {
          const [row, col] = parseA1(key)
          for (const text of withNames(f, names, i)) rects.push(...resolvedDynamic(ctx, text, i, row, col, sheets))
        }
        formulas.push({ id, sheet: i, text: f, rects })
      }
    })
  }
  m = { formulas, sheets, names, affected: new Map() }
  models.set(ctx, m)
  return m
}

/**
 * Seeds + their spill cells (either core) + formulas (transitively) referencing those cells
 * (static references and resolved OFFSET / INDIRECT targets only; an unresolved dynamic target
 * never matches).
 */
/** Row band size of the reference index (closure). */
const BAND = 64
/** References spanning more bands than this are checked for every cell (whole columns, ...). */
const WIDE_BANDS = 256

interface RefIndex {
  /** anchor -> its spill cells in either core */
  spills: Map<string, string[]>
  /** sheet -> band -> references (formula id + rect) touching that band */
  bands: Map<number, Map<number, { id: string; r: Rect }[]>>
  /** sheet -> references spanning more than WIDE_BANDS bands */
  wide: Map<number, { id: string; r: Rect }[]>
}

const indexes = new WeakMap<KnownBugContext, RefIndex>()

/**
 * Every formula's references (static + resolved dynamic) and spill-placement boxes, indexed by
 * sheet and row band, plus each anchor's spill cells. Built once per step.
 */
function refIndex(ctx: KnownBugContext): RefIndex {
  let ix = indexes.get(ctx)
  if (ix) return ix
  ix = { spills: new Map(), bands: new Map(), wide: new Map() }
  indexes.set(ctx, ix)
  for (const snap of [ctx.ref, ctx.live]) {
    snap.sheets.forEach((sh, i) => {
      for (const [key, raw] of Object.entries(sh.cells)) {
        const sp = (raw as SnapCell).sp
        if (!sp) continue
        const anchor = `${i}!${a1(sp.row, sp.col)}`
        const list = ix!.spills.get(anchor) ?? []
        list.push(`${i}!${key}`)
        ix!.spills.set(anchor, list)
      }
    })
  }
  const add = (id: string, r: Rect) => {
    const b1 = Math.floor(r.r1 / BAND), b2 = Math.floor(r.r2 / BAND)
    if (b2 - b1 > WIDE_BANDS) {
      const w = ix!.wide.get(r.sheet) ?? []
      w.push({ id, r })
      ix!.wide.set(r.sheet, w)
      return
    }
    let bands = ix!.bands.get(r.sheet)
    if (!bands) ix!.bands.set(r.sheet, (bands = new Map()))
    for (let k = b1; k <= b2; k++) {
      const list = bands.get(k) ?? []
      list.push({ id, r })
      bands.set(k, list)
    }
  }
  for (const f of model(ctx).formulas) {
    for (const r of f.rects) add(f.id, r)
    // Spill placement depends on the cells of the result box: an anchor whose spill area (either
    // core) or, when it shows #SPILL!, whose corrected result box holds an affected cell is affected.
    add(f.id, spillArea([ctx.ref, ctx.live], f.id))
    if ([ctx.ref, ctx.live].some((x) => isErr(cellAt(x, f.id)?.v, '#SPILL!'))) add(f.id, correctedBox(ctx, f))
  }
  return ix
}

/**
 * Seeds + their spill cells (either core) + formulas (transitively) referencing those cells or
 * placing a spill over them (worklist over the reference index; same result as the fixpoint).
 */
function closure(ctx: KnownBugContext, seeds: Set<string>): Set<string> {
  const affected = new Set(seeds)
  if (!affected.size) return affected
  const ix = refIndex(ctx)
  const queue = [...affected]
  const push = (id: string) => {
    if (affected.has(id)) return
    affected.add(id)
    queue.push(id)
  }
  while (queue.length) {
    const id = queue.pop()!
    for (const c of ix.spills.get(id) ?? []) push(c)
    const bang = id.indexOf('!')
    const sheet = Number(id.slice(0, bang))
    const [row, col] = parseA1(id.slice(bang + 1))
    const hit = (e: { id: string; r: Rect }) => {
      if (!affected.has(e.id) && row >= e.r.r1 && row <= e.r.r2 && col >= e.r.c1 && col <= e.r.c2) push(e.id)
    }
    for (const e of ix.bands.get(sheet)?.get(Math.floor(row / BAND)) ?? []) hit(e)
    for (const e of ix.wide.get(sheet) ?? []) hit(e)
  }
  return affected
}

/** Cells downstream (spills + transitive formula dependents) of `cells`, including them. */
export function downstreamOf(ctx: KnownBugContext, cells: Set<string>): Set<string> {
  return closure(ctx, new Set(cells))
}

/** The affected set of one entry for this step (computed once). */
function affectedFor(ctx: KnownBugContext, id: string, seed: (f: FormulaInfo, m: StepModel) => boolean): Set<string> {
  const m = model(ctx)
  let set = m.affected.get(id)
  if (!set) {
    set = closure(ctx, new Set(m.formulas.filter((f) => seed(f, m)).map((f) => f.id)))
    m.affected.set(id, set)
  }
  return set
}

/** The formula text followed by the formulas of the defined names it uses (one level). */
function withNames(text: string, names: Map<string, string>, here: number): string[] {
  const out = [text]
  for (const t of tokenize(text)) {
    if (t.type !== 'name') continue
    const f = lookupName(names, here, String(t.value ?? t.text).toUpperCase())
    if (f) out.push(f)
  }
  return out
}

/**
 * "<sheet>!<A1>" of a value/spill difference, or null for any other kind of difference. A whole
 * cell present on one side only counts only when that side holds nothing but a value and/or a
 * spill parent: a one-sided formula, style or array range (a deleted formula cell, ...) is never a
 * value difference. With the step's snapshots (`ctx`), a style on the present side also passes
 * when it is exactly the row / column style the absent cell inherits on the other side (whole-line
 * formatting stamps the line style onto existing cells: the effective style is the same).
 */
export const cellOf = (d: DiffEntry, ctx?: { ref: Snapshot; live: Snapshot }) => {
  const m = CELL_VALUE_PATH.exec(d.path)
  if (!m) return null
  if (m[3] === undefined) {
    const present = (d.ref === undefined ? d.live : d.live === undefined ? d.ref : undefined) as Record<string, unknown> | undefined
    if (!present || typeof present !== 'object') return null
    for (const k of Object.keys(present)) {
      if (k === 'v' || k === 'sp') continue
      if (k !== 'st' || !ctx) return null
      const absent = d.ref === undefined ? ctx.ref : ctx.live
      const [row, col] = parseA1(m[2])
      const line = absent.sheets[Number(m[1])] as { rows: Record<string, { st?: string }>; cols: Record<string, { st?: string }> } | undefined
      if ((line?.rows[row]?.st ?? line?.cols[col]?.st) !== present.st) return null
    }
  }
  return `${m[1]}!${m[2]}`
}

// ---------------------------------------------------------------------------------------------
// Corrected results: an excused cell must hold what v1 itself computes with its bug neutralised
// ---------------------------------------------------------------------------------------------

/** Anchors producing a cell's value in either core: the cell itself if it holds a formula, else its spill parent. */
function producers(ctx: KnownBugContext, id: string): string[] {
  const out = new Set<string>()
  const i = id.slice(0, id.indexOf('!'))
  for (const snap of [ctx.ref, ctx.live]) {
    const c = cellAt(snap, id)
    if (!c) continue
    if (c.f !== undefined) out.add(id)
    else if (c.sp) out.add(`${i}!${a1(c.sp.row, c.sp.col)}`)
  }
  return [...out]
}

const rewriteContext = (ctx: KnownBugContext, here: number): RewriteContext => {
  const m = model(ctx)
  return { here, sheets: m.sheets, name: (h, n) => lookupName(m.names, h, n), live: ctx.live }
}

const blocks = (c: SnapCell | undefined) => !!c && (c.f !== undefined || !!c.sp || (c.v !== null && c.v !== undefined))

/** Does a merged range of `snap`'s sheet meet the box r1:c1..r2:c2? (Snapshot merges are JSON RangeAddress strings.) */
function mergesMeet(snap: Snapshot, sheet: number, r1: number, c1: number, r2: number, c2: number): boolean {
  const merges = ((snap.sheets[sheet] as { props?: { merges?: string[] } } | undefined)?.props?.merges ?? []) as string[]
  for (const s of merges) {
    const m = JSON.parse(s) as ArrayBox
    const mr1 = Math.min(m.start.row, m.end.row), mr2 = Math.max(m.start.row, m.end.row)
    const mc1 = Math.min(m.start.col, m.end.col), mc2 = Math.max(m.start.col, m.end.col)
    if (mr1 <= r2 && r1 <= mr2 && mc1 <= c2 && c1 <= mc2) return true
  }
  return false
}

/**
 * Does `result` (a corrected evaluation of the formula at `anchor`), placed at the anchor, give
 * exactly live's state there? A multi-cell result spills unless a cell of its box holds anything
 * not spilled by this anchor in live (then the anchor must be #SPILL!). Every live spill child of
 * the anchor must lie in the box with the result's value, and every box cell must be spilled by it.
 */
function placesLikeLive(ctx: KnownBugContext, anchor: string, result: unknown): boolean {
  if (result === undefined) return false
  const sheet = Number(anchor.slice(0, anchor.indexOf('!')))
  const [ar, ac] = parseA1(anchor.slice(anchor.indexOf('!') + 1))
  const live = (ctx.live.sheets[sheet]?.cells ?? {}) as Record<string, SnapCell>
  const lc = live[a1(ar, ac)]
  if (!lc || lc.f === undefined || lc.sp) return false
  const grid = (Array.isArray(result) ? result : [[result]]) as unknown[][]
  const h = grid.length, w = grid[0]?.length ?? 0
  if (!h || !w) return false
  const owned = (c: SnapCell | undefined) => !!c?.sp && c.sp.row === ar && c.sp.col === ac
  let blocked = false
  if (h * w > 1) {
    if (ar + h - 1 > MAX_R || ac + w - 1 > MAX_C) blocked = true
    // Excel: a spill range holding merged cells is blocked (#SPILL!), anchor included.
    if (mergesMeet(ctx.live, sheet, ar, ac, ar + h - 1, ac + w - 1)) blocked = true
    for (let i = 0; i < h && !blocked; i++)
      for (let j = 0; j < w && !blocked; j++) {
        if (!i && !j) continue
        const c = live[a1(ar + i, ac + j)]
        if (!owned(c) && blocks(c)) blocked = true
      }
  }
  if (!sameScalar(anchorScalar(lc.v), blocked ? { error: '#SPILL!' } : anchorScalar(grid[0][0]))) return false
  for (const k of ownedCells(ctx.live, sheet, ar, ac)) {
    const c = live[k]
    const [r, cc] = parseA1(k)
    const i = r - ar, j = cc - ac
    if (blocked || i < 0 || j < 0 || i >= h || j >= w || !sameScalar(anchorScalar(c.v), anchorScalar(grid[i][j]))) return false
  }
  if (!blocked && h * w > 1) for (let i = 0; i < h; i++) for (let j = 0; j < w; j++) if ((i || j) && !owned(live[a1(ar + i, ac + j)])) return false
  return true
}

type ArrayBox = { start: { row: number; col: number }; end: { row: number; col: number } }

/**
 * Legacy (CSE) array member at `anchor`: the array range both cores record for it (same box), if the
 * cell lies inside it. Its producer is the array formula evaluated at the box's top-left.
 */
function cseBox(ctx: KnownBugContext, anchor: string): { r1: number; c1: number; r2: number; c2: number } | null {
  const l = cellAt(ctx.live, anchor) as (SnapCell & { ar?: ArrayBox }) | undefined
  const r = cellAt(ctx.ref, anchor) as (SnapCell & { ar?: ArrayBox }) | undefined
  // Same box in both cores, or (v1-arrayRange-not-moved-by-band-edits) live's box is v1's stale
  // box moved by this step's band edit: the members are corrected against live's box.
  // Or (v1-paste-drops-cse-array) v1 holds no box where this step pasted a whole live array.
  if (!l?.ar) return null
  if (!r?.ar ? !pastedCseArray(ctx, anchor) : JSON.stringify(l.ar) !== JSON.stringify(r.ar) && !staleBandArray(ctx, anchor)) return null
  const b = { r1: Math.min(l.ar.start.row, l.ar.end.row), c1: Math.min(l.ar.start.col, l.ar.end.col), r2: Math.max(l.ar.start.row, l.ar.end.row), c2: Math.max(l.ar.start.col, l.ar.end.col) }
  const [row, col] = parseA1(anchor.slice(anchor.indexOf('!') + 1))
  return row >= b.r1 && row <= b.r2 && col >= b.c1 && col <= b.c2 ? b : null
}

/**
 * Does `result` (the array formula evaluated at the box's top-left) fill the CSE box exactly as live
 * holds it? Excel / v1 fill rule: a single row or column repeats across the box, a smaller result
 * pads with #N/A, blanks show 0. Every member must hold the same formula and box in live.
 */
function fillsCseLikeLive(ctx: KnownBugContext, anchor: string, box: { r1: number; c1: number; r2: number; c2: number }, result: unknown): boolean {
  if (result === undefined) return false
  const sheet = Number(anchor.slice(0, anchor.indexOf('!')))
  const live = (ctx.live.sheets[sheet]?.cells ?? {}) as Record<string, SnapCell & { ar?: ArrayBox }>
  const text = live[anchor.slice(anchor.indexOf('!') + 1)]?.f
  const ar = JSON.stringify(live[anchor.slice(anchor.indexOf('!') + 1)]?.ar)
  const grid = (Array.isArray(result) ? result : [[result]]) as unknown[][]
  const h = grid.length, w = grid[0]?.length ?? 0
  if (!h || !w) return false
  for (let r = box.r1; r <= box.r2; r++)
    for (let c = box.c1; c <= box.c2; c++) {
      const cell = live[a1(r, c)]
      if (!cell || cell.f !== text || JSON.stringify(cell.ar) !== ar || cell.sp) return false
      const i = h === 1 ? 0 : r - box.r1, j = w === 1 ? 0 : c - box.c1
      const v = i < h && j < w ? grid[i][j] : { error: '#N/A' }
      if (!sameScalar(anchorScalar(cell.v), anchorScalar(v === null || v === undefined ? 0 : v))) return false
    }
  return true
}

/** The anchor's formula (same text in both cores) re-evaluated by the corrected v1 evaluator in `wb` matches live. */
function correctedMatches(ctx: KnownBugContext, wb: WB, anchor: string): boolean {
  const text = cellAt(ctx.live, anchor)?.f
  if (text === undefined || cellAt(ctx.ref, anchor)?.f !== text) return false
  const sheet = Number(anchor.slice(0, anchor.indexOf('!')))
  const box = cseBox(ctx, anchor)
  if (box) return fillsCseLikeLive(ctx, anchor, box, correctedEval(wb, text, sheet, box.r1, box.c1, rewriteContext(ctx, sheet)))
  const [row, col] = parseA1(anchor.slice(anchor.indexOf('!') + 1))
  if (placesLikeLive(ctx, anchor, correctedEval(wb, text, sheet, row, col, rewriteContext(ctx, sheet)))) return true
  // Open-ended references (A:A, 1:1, also through names and the references INDEX / OFFSET return)
  // follow live's own design rule, which v1 cannot be made to follow: there the corrected result
  // is the LIVE evaluator re-evaluating the formula afresh against live's settled state. (A stored
  // result that is stale, corrupted or not a fixpoint of its own extent does not match.)
  if (!ctx.liveWb || !hasOpenEnded(ctx, text, sheet)) return false
  const engine = ctx.liveWb.engine as Evaluator
  const id = ctx.liveWb.sheets[sheet]?.id
  if (!engine?.evaluate || !id) return false
  let again: unknown
  try {
    again = silently(() => engine.evaluate!(text, id, { row, col }))
  } catch {
    return false
  }
  return placesLikeLive(ctx, anchor, again)
}

/** Does the formula (or a defined name it uses) contain a whole-column / whole-row reference? */
function hasOpenEnded(ctx: KnownBugContext, text: string, sheet: number): boolean {
  const m = model(ctx)
  return formulaRects(text, sheet, m.sheets, m.names).some((r) => r.kind === 'cols' || r.kind === 'rows' || r.r2 >= MAX_R || r.c2 >= MAX_C)
}

/** Circular-reference seeds (cycle entries): Excel and live give 0 with no spill. */
function circularOk(ctx: KnownBugContext, anchor: string): boolean {
  if (!ctx.liveCircular?.has(anchor)) return false
  const c = cellAt(ctx.live, anchor)
  if (!c || c.f === undefined || c.sp) return false
  if (!sameScalar(anchorScalar(c.v), 0) && !keepsItsValue(ctx, anchor, c)) return false
  const sheet = Number(anchor.slice(0, anchor.indexOf('!')))
  const [ar, ac] = parseA1(anchor.slice(anchor.indexOf('!') + 1))
  return !Object.values(ctx.live.sheets[sheet]?.cells ?? {}).some((x) => (x as SnapCell).sp?.row === ar && (x as SnapCell).sp?.col === ac)
}

/**
 * Engine semantics 9: a formula whose computed reference reads only ITSELF keeps its value
 * (flagged circular). Holds when the formula's text is unchanged by the step, it holds exactly the
 * value it had before the step, and its dynamic target covers its own cell.
 */
function keepsItsValue(ctx: KnownBugContext, anchor: string, c: SnapCell): boolean {
  if (!ctx.liveBefore) return false
  const sheet = Number(anchor.slice(0, anchor.indexOf('!')))
  const [row, col] = parseA1(anchor.slice(anchor.indexOf('!') + 1))
  const at = beforePos(ctx.op, ctx.live.sheets.length, sheet, row, col)
  const was = at && (ctx.liveBefore.sheets[sheet]?.cells[a1(at[0], at[1])] as SnapCell | undefined)
  if (!was || was.f === undefined || !sameScalar(anchorScalar(was.v), anchorScalar(c.v))) return false
  const f = model(ctx).formulas.find((x) => x.id === anchor && x.text === c.f)
  const own: Rect = { sheet, r1: row, c1: col, r2: row, c2: col, kind: 'area' }
  return !!f && [...f.rects.filter((r) => r.kind === 'dynamic'), ...indexRects(f.text, f.sheet, model(ctx).sheets)].some((r) => intersects(r, own))
}

/** Seeds of the cycle entries (registered below); each is trusted when circularOk. */
const CIRCULAR_SEEDERS: ((ctx: KnownBugContext) => Set<string>)[] = []

const silently = <T>(fn: () => T): T => {
  const e = console.error, w = console.warn
  console.error = console.warn = () => {}
  try {
    return fn()
  } finally {
    console.error = e
    console.warn = w
  }
}

/** Overwrite cells of a v1 clone with live's values (anchors first: their spills vanish with them). */
function inject(ctx: KnownBugContext, wb: WB, cells: Iterable<string>): void {
  if (!ctx.liveWb) return
  const list = [...cells].sort((x, y) => Number(!!cellAt(ctx.live, x)?.sp) - Number(!!cellAt(ctx.live, y)?.sp))
  silently(() =>
    wb.withoutHistory(() => {
      for (const id of list) {
        const i = Number(id.slice(0, id.indexOf('!')))
        const [row, col] = parseA1(id.slice(id.indexOf('!') + 1))
        const sheet = wb.sheets[i]
        if (!sheet) continue
        const v = ctx.liveWb!.sheets[i]?.getValue(row, col) ?? null
        const styleId = sheet.getCell(row, col)?.styleId
        wb.setCell(sheet.id, row, col, v === null && !styleId ? undefined : { value: v, ...(styleId ? { styleId } : {}) })
      }
    })
  )
}

/** An anchor's cells in live: itself and its live spill children. */
function liveArea(ctx: KnownBugContext, anchor: string): string[] {
  const sheet = Number(anchor.slice(0, anchor.indexOf('!')))
  const [ar, ac] = parseA1(anchor.slice(anchor.indexOf('!') + 1))
  const out = [anchor]
  for (const k of ownedCells(ctx.live, sheet, ar, ac)) out.push(`${sheet}!${k}`)
  return out
}

/** Anchor -> true (corrected result), 'circular' (a cycle seed Excel and live zero), false. */
const trusts = new WeakMap<KnownBugContext, Map<string, boolean | 'circular'>>()

/**
 * Trusted anchors of the step: producers of the differing cells whose live result is the
 * CORRECTED result. Phase 1 re-evaluates each with the corrected v1 evaluator against v1's own
 * state (the bug neutralised, inputs as v1 has them). Phase 2 (dependents: their v1 inputs are
 * themselves excused cells) re-evaluates the rest in a fresh v1 clone in which every trusted area
 * and every injected cell holds live's value, repeating until nothing more is trusted. Cycle seeds
 * live gives 0 (Excel) are trusted as such.
 */
function trustFor(ctx: KnownBugContext): Map<string, boolean | 'circular'> {
  let t = trusts.get(ctx)
  if (t) return t
  t = new Map()
  trusts.set(ctx, t)
  const cand = new Set<string>()
  for (const d of ctx.diffs) {
    const c = cellOf(d, ctx)
    if (c) for (const p of producers(ctx, c)) cand.add(p)
  }
  if (!cand.size) return t
  const circ = new Set<string>()
  for (const seeds of CIRCULAR_SEEDERS) for (const s of seeds(ctx)) if (circularOk(ctx, s)) circ.add(s)
  for (const a of cand) t.set(a, correctedMatches(ctx, ctx.refWb, a) || (circ.has(a) ? 'circular' : false))
  const pending = [...cand].filter((a) => !t!.get(a)).sort((x, y) => {
    const [xs, ys] = [Number(x.slice(0, x.indexOf('!'))), Number(y.slice(0, y.indexOf('!')))]
    if (xs !== ys) return xs - ys
    const [xr, xc] = parseA1(x.slice(x.indexOf('!') + 1)), [yr, yc] = parseA1(y.slice(y.indexOf('!') + 1))
    return xr - yr || xc - yc
  })
  if (!pending.length || !ctx.liveWb) return t
  const clone = silently(() => cloneWorkbook(ctx.refWb, REF))
  const trusted = [...t].filter(([, ok]) => ok).flatMap(([a]) => liveArea(ctx, a))
  inject(ctx, clone, [...trusted, ...(ctx.injected ?? [])])
  for (let progress = true; progress && pending.length; ) {
    progress = false
    for (let k = 0; k < pending.length; k++) {
      if (!correctedMatches(ctx, clone, pending[k])) continue
      t.set(pending[k], true)
      inject(ctx, clone, liveArea(ctx, pending[k]))
      pending.splice(k--, 1)
      progress = true
    }
  }
  return t
}

/**
 * Every producer of the cell's value (either core) is a trusted anchor of the step. Cycle seeds
 * trusted only as circular (live 0, Excel 0) count only for the cycle entries (`circular`).
 */
export function cellTrusted(ctx: KnownBugContext, cell: string, circular = false): boolean {
  const ps = producers(ctx, cell)
  const t = trustFor(ctx)
  return ps.length > 0 && ps.every((p) => t.get(p) === true || (circular && t.get(p) === 'circular'))
}

export const KNOWN_REFERENCE_BUGS: KnownReferenceBug[] = []

/** The seed set a cycle entry computes for the step (it caches it under "seeds:<id>"; empty when it has none). */
function seederOf(bug: KnownReferenceBug): (ctx: KnownBugContext) => Set<string> {
  // A cell no sheet can hold: the entry computes (and caches) its seeds, and the cell is never affected.
  const probe: DiffEntry = { path: '$.sheets[0].cells.XFE1048577.v', ref: 0, live: 1 }
  return (ctx) => {
    bug.explains(ctx, probe)
    return model(ctx).affected.get('seeds:' + bug.id) ?? new Set()
  }
}

// (Former entry "v1-move-truncates-transpose-spill", seed 545: cut/paste of =TRANSPOSE(F9:H10) spilling
// only 2 rows in v1. It is an instance of explicit-range clipping below: v1 clips F9:H10 to its
// high-water used extent (column G), so the transposed result loses a row; with data in F9 and H10
// v1 spills the full 3×2.)

// ---------------------------------------------------------------------------------------------
// 1. Explicit-range clipping
// ---------------------------------------------------------------------------------------------

KNOWN_REFERENCE_BUGS.push({
  id: 'v1-explicit-range-clipping',
  explanation:
    'v1 clips EVERY materialised range (SORT(E7:H8), UNIQUE(C11:F11), A1:A5*2, OFFSET(E10,-1,0,3,1), …) to a used ' +
    'extent that grows during evaluation — order-dependent and not Excel behaviour (Excel: SORT(E7:H8) over blanks is ' +
    'a 2×4 array of zeros). Live materialises explicit ranges at full size and clips only open-ended references. ' +
    "Explains only values / spills of: formulas referencing an explicit range (or a fixed-size OFFSET/INDIRECT " +
    "target, not 1×1; v1's clip extent at its last evaluation is history-dependent), their spill cells, and formulas " +
    '(transitively) referencing those cells, and only where live holds the CORRECTED result (v1 re-evaluating with ' +
    'its clipping, blank and open-ended bugs neutralised; see cellTrusted).',
  repro: [{ k: 'set', s: 0, r: 0, c: 0, v: '=SORT(E7:H8)' }],
  explains(ctx, d) {
    const cell = cellOf(d, ctx)
    if (!cell) return false
    // Any explicit range can be clipped: v1's extent at the time it last evaluated the formula is
    // history-dependent (it may since have grown), so the static extent cannot decide; the
    // corrected-result check (cellTrusted) does.
    return affectedFor(ctx, this.id, (f) => f.rects.some((r) => r.kind === 'range' || (r.kind === 'dynamic' && (r.r2 > r.r1 || r.c2 > r.c1)))).has(cell) && cellTrusted(ctx, cell)
  }
})

// ---------------------------------------------------------------------------------------------
// 2. Blank source cells in array results: #N/A / unstored in v1, 0 in Excel and live
// ---------------------------------------------------------------------------------------------

const ARRAY_FN = /\b(SORT|SORTBY|UNIQUE|FILTER|TRANSPOSE)\(/gi

/** Cell at "<sheet>!<A1>" in a snapshot. */
const cellAt = (snap: Snapshot, id: string) => {
  const bang = id.indexOf('!')
  return snap.sheets[Number(id.slice(0, bang))]?.cells[id.slice(bang + 1)] as SnapCell | undefined
}


/** Seeds of the blank class: array-function formulas whose source is a plain reference holding a blank in v1. */
function blankSeeds(ctx: KnownBugContext): Set<string> {
  const m = model(ctx)
  const key = 'blank-seeds'
  let set = m.affected.get(key)
  if (set) return set
  set = new Set<string>()
  for (const f of m.formulas) {
    outer: for (const text of withNames(f.text, m.names, f.sheet)) {
    ARRAY_FN.lastIndex = 0
    for (let x = ARRAY_FN.exec(text); x; x = ARRAY_FN.exec(text)) {
      const args = splitArgs(text, x.index + x[0].length)
      const r = args && plainRef(args[0], f.sheet, m.sheets)
      if (!r) continue
      const sheet = ctx.refWb.sheets[r.sheet]
      // Any blank inside the source (bounded for whole columns / rows).
      const rows = Math.min(r.r2, r.r1 + 200), cols = Math.min(r.c2, r.c1 + 50)
      for (let row = r.r1; row <= rows; row++)
        for (let col = r.c1; col <= cols; col++) {
          const v = sheet?.getValue(row, col)
          if (v === null || v === undefined || v === '') {
            set.add(f.id)
            break outer
          }
        }
    }
    }
  }
  m.affected.set(key, set)
  return set
}

KNOWN_REFERENCE_BUGS.push({
  id: 'v1-blank-in-sort-unique-is-NA',
  explanation:
    'v1 turns BLANK source cells of SORT / SORTBY / UNIQUE / FILTER / TRANSPOSE results into #N/A (SORT(A2:C3) over ' +
    'blanks spills #N/A) or leaves them unstored, where Excel coerces blanks to 0 — live is correct. Seeds: formulas ' +
    'calling one of these functions whose first argument is a plain reference containing at least one blank cell in ' +
    'v1. Explains value / spill differences of seeds, their spill cells and (transitive) dependents whose live ' +
    'result is the corrected one (v1 re-evaluating with blanks kept blank; see cellTrusted).',
  repro: [
    { k: 'set', s: 0, r: 4, c: 0, v: '5' },
    { k: 'set', s: 0, r: 2, c: 6, v: '=SORT(A2:$C$3)' }
  ],
  explains(ctx, d) {
    const cell = cellOf(d, ctx)
    if (!cell) return false
    const seeds = blankSeeds(ctx)
    if (!seeds.size) return false
    let affected = model(ctx).affected.get(this.id)
    if (!affected) model(ctx).affected.set(this.id, (affected = closure(ctx, seeds)))
    return affected.has(cell) && cellTrusted(ctx, cell)
  }
})

// ---------------------------------------------------------------------------------------------
// 3. Open-ended references clip to a different extent (deliberate Cellar design)
// ---------------------------------------------------------------------------------------------

KNOWN_REFERENCE_BUGS.push({
  id: 'v1-open-ended-clipping-extent',
  explanation:
    "Neither core can spill A:A or 1:1 at Excel's full 1,048,576 rows / 16,384 cols, so open-ended references are " +
    "clipped by design. Live's rule: clip to the sheet's data bounds, frozen per calculation round, excluding spill " +
    "children (deterministic). v1 clips to an order-dependent high-water mark. Explains only values / spills of " +
    'formulas containing an open-ended reference (whole column / row, also via a defined name), their spill cells and ' +
    'their (transitive) dependents. Includes FILTER size-mismatch cases where live gives #VALUE! (Excel agrees).',
  repro: [{ k: 'set', s: 0, r: 7, c: 3, v: '=TRANSPOSE(6:6)' }],
  explains(ctx, d) {
    const cell = cellOf(d, ctx)
    if (!cell) return false
    return affectedFor(ctx, this.id, (f) => f.rects.some((r) => r.kind === 'cols' || r.kind === 'rows')).has(cell) && cellTrusted(ctx, cell)
  }
})

// ---------------------------------------------------------------------------------------------
// 4. A formula cell inside another formula's spill range blocks THAT spill (not its own)
// ---------------------------------------------------------------------------------------------

const isErr = (v: unknown, code: string) => !!v && typeof v === 'object' && (v as { error?: string }).error === code

KNOWN_REFERENCE_BUGS.push({
  id: 'v1-spill-blocked-by-formula-cell',
  explanation:
    "Excel: a formula cell is never blocked by another formula's spill; the anchor whose spill range contains a " +
    'non-empty cell gets #SPILL!. E.g. =SEQUENCE(1,3) in C12, then fill right puts =SEQUENCE(1,3) in D12: D12 shows 1 ' +
    '(spilling D12:F12) and C12 shows #SPILL!. v1 sometimes gives the formula cell #SPILL! instead. Seeds: formula ' +
    'cells (same formula in both cores) that v1 shows as #SPILL! or as a spill child while their own spill succeeds in ' +
    'live; plus the competing anchors (live #SPILL!, not #SPILL! in v1) whose v1 spill covered a seed. Explains value / ' +
    'spill differences of seeds, their spills and their (transitive) dependents.',
  repro: [
    { k: 'set', s: 0, r: 11, c: 2, v: '=SEQUENCE(1,3)' },
    { k: 'fill', s: 0, a: [8, 3, 11, 3], dir: 'right' }
  ],
  explains(ctx, d) {
    const cell = cellOf(d, ctx)
    if (!cell) return false
    const m = model(ctx)
    let affected = m.affected.get(this.id)
    if (!affected) {
      const seeds = new Set<string>()
      for (const f of m.formulas) {
        const r = cellAt(ctx.ref, f.id), l = cellAt(ctx.live, f.id)
        if (!r || !l || l.f === undefined || r.f !== l.f) continue
        if ((isErr(r.v, '#SPILL!') || r.sp) && !isErr(l.v, '#SPILL!')) seeds.add(f.id)
      }
      if (seeds.size) {
        // Competing anchors: #SPILL! in live only, whose v1 spill covered a seed (v1 spill box from
        // its stored spill children, plus the anchor itself).
        for (const f of m.formulas) {
          const r = cellAt(ctx.ref, f.id), l = cellAt(ctx.live, f.id)
          if (!r || !l || !isErr(l.v, '#SPILL!') || isErr(r.v, '#SPILL!')) continue
          const sheet = f.id.slice(0, f.id.indexOf('!'))
          const [ar, ac] = parseA1(f.id.slice(f.id.indexOf('!') + 1))
          let r2 = ar, c2 = ac
          for (const [k, c] of Object.entries(ctx.ref.sheets[Number(sheet)]?.cells ?? {})) {
            const sp = (c as SnapCell).sp
            if (!sp || sp.row !== ar || sp.col !== ac) continue
            const [kr, kc] = parseA1(k)
            if (kr > r2) r2 = kr
            if (kc > c2) c2 = kc
          }
          const covers = [...seeds].some((sd) => {
            if (!sd.startsWith(sheet + '!')) return false
            const [sr, sc] = parseA1(sd.slice(sd.indexOf('!') + 1))
            return sr >= ar && sr <= r2 && sc >= ac && sc <= c2
          })
          if (covers) seeds.add(f.id)
        }
      }
      m.affected.set(this.id, (affected = closure(ctx, seeds)))
    }
    return affected.has(cell) && cellTrusted(ctx, cell)
  }
})

// ---------------------------------------------------------------------------------------------
// 4b. A spill range holding merged cells (approved 2026-11-12)
// ---------------------------------------------------------------------------------------------

KNOWN_REFERENCE_BUGS.push({
  id: 'v1-spill-into-merged-cells',
  explanation:
    'Excel: a dynamic array whose spill range contains merged cells shows #SPILL! ("Spill range has merged cells"). ' +
    'Live does; v1 ignores merges and spills over them. E.g. merge A5:C6, then A4 =OFFSET(B10,-1,0,2,1): live #SPILL!, ' +
    'v1 spills 0, 0 into A4:A5. Seeds: formulas (same text in both cores) that are #SPILL! in live and not in v1, whose ' +
    "corrected result box (the formula re-evaluated) is multi-cell, meets a merged range, and holds nothing else that " +
    "would block it in live (so the merge alone blocks it). Explains value / spill differences of seeds, their spill " +
    "cells in either core and their (transitive) dependents, where live holds the corrected result (the corrected " +
    'placement treats merged cells as blockers).',
  repro: [
    { k: 'merge', s: 0, a: [4, 0, 5, 2] },
    { k: 'set', s: 0, r: 3, c: 0, v: '=OFFSET(B10,-1,0,2,1)' }
  ],
  explains(ctx, d) {
    const cell = cellOf(d, ctx)
    if (!cell) return false
    const m = model(ctx)
    let affected = m.affected.get(this.id)
    if (!affected) {
      const seeds = new Set<string>()
      for (const f of m.formulas) {
        const r = cellAt(ctx.ref, f.id), l = cellAt(ctx.live, f.id)
        if (!r || !l || l.f === undefined || r.f !== l.f || !isErr(l.v, '#SPILL!') || isErr(r.v, '#SPILL!')) continue
        const b = correctedBox(ctx, f)
        if (b.r1 === b.r2 && b.c1 === b.c2) continue
        if (!mergesMeet(ctx.live, f.sheet, b.r1, b.c1, b.r2, b.c2)) continue
        const live = (ctx.live.sheets[f.sheet]?.cells ?? {}) as Record<string, SnapCell>
        let other = false
        for (let rr = b.r1; rr <= b.r2 && !other; rr++)
          for (let cc = b.c1; cc <= b.c2 && !other; cc++) if ((rr !== b.r1 || cc !== b.c1) && blocks(live[a1(rr, cc)])) other = true
        if (!other) seeds.add(f.id)
      }
      m.affected.set(this.id, (affected = closure(ctx, seeds)))
    }
    return affected.has(cell) && cellTrusted(ctx, cell)
  }
})

// (Entry "v1-indirect-missing-sheet" was approved but removed on 2026-11-11: it no longer reproduces
// standalone. With in-extent data both cores agree; the remaining case (seed 859 shape,
// =INDIRECT("Sheet2!C2")=TRANSPOSE(H2:$J2) with no Sheet2) now has v1 #REF! (Excel-correct) vs live 0,
// i.e. the opposite direction — excusing it would hide a live error. Re-add when live gives #REF!.)

// ---------------------------------------------------------------------------------------------
// 6. Dynamic self-reference (circular in Excel and live; v1 reads its own stale value)
// ---------------------------------------------------------------------------------------------

/**
 * "<sheetIndex>!<A1>" of every cell the workbook's engine currently flags as part of a circular
 * reference (FormulaEngine.getCircularReferences; empty when the engine has no such method).
 */
export function circularCells(wb: WB): Set<string> {
  const engine = wb.engine as unknown as { getCircularReferences?: () => { sheetId: string; row: number; col: number }[] } | null
  const out = new Set<string>()
  const list = engine?.getCircularReferences?.() ?? []
  for (const c of list) {
    const i = wb.sheets.findIndex((s) => s.id === c.sheetId)
    if (i >= 0) out.add(`${i}!${a1(c.row, c.col)}`)
  }
  return out
}

/**
 * Targets of INDEX(<plain ref>, n[, m]) with integer-literal arguments: a cell, or a whole row /
 * column of the range when n or m is 0 / omitted on a 2-D range (Excel semantics).
 */
function indexRects(formula: string, here: number, sheets: { name: string }[]): Rect[] {
  const out: Rect[] = []
  const re = /\bINDEX\(/gi
  for (let m = re.exec(formula); m; m = re.exec(formula)) {
    const args = splitArgs(formula, m.index + m[0].length)
    if (!args || args.length < 2 || args.length > 3 || !args.slice(1).every((a) => INT.test(a))) continue
    const r = plainRef(args[0], here, sheets)
    if (!r || r.kind !== 'range') continue
    const h = r.r2 - r.r1 + 1, w = r.c2 - r.c1 + 1
    let n = Number(args[1]), k = args[2] === undefined ? undefined : Number(args[2])
    // INDEX(oneRow, n) picks column n.
    if (k === undefined && h === 1 && w > 1) {
      k = n
      n = 1
    }
    if (n < 0 || n > h || (k !== undefined && (k < 0 || k > w))) continue
    const rows: [number, number] = n === 0 ? [r.r1, r.r2] : [r.r1 + n - 1, r.r1 + n - 1]
    const cols: [number, number] = k === undefined ? (w === 1 ? [r.c1, r.c1] : [r.c1, r.c2]) : k === 0 ? [r.c1, r.c2] : [r.c1 + k - 1, r.c1 + k - 1]
    out.push({ sheet: r.sheet, r1: rows[0], r2: rows[1], c1: cols[0], c2: cols[1], kind: 'dynamic' })
  }
  return out
}

/** Bounding box of a formula cell and its spill children (in the given snapshots). */
function spillArea(snaps: Snapshot[], id: string): Rect {
  const sheet = Number(id.slice(0, id.indexOf('!')))
  const [ar, ac] = parseA1(id.slice(id.indexOf('!') + 1))
  const box: Rect = { sheet, r1: ar, c1: ac, r2: ar, c2: ac, kind: 'area' }
  for (const snap of snaps) {
    for (const k of ownedCells(snap, sheet, ar, ac)) {
      const [kr, kc] = parseA1(k)
      if (kr > box.r2) box.r2 = kr
      if (kc > box.c2) box.c2 = kc
    }
  }
  return box
}

/**
 * v1 spill area of a formula, widened to the statically known full result box of TRANSPOSE / SORT
 * over an explicit range — but only if v1 actually spilled it (its spill may be clipped short).
 */
function fullArea(ctx: KnownBugContext, f: FormulaInfo): Rect {
  const area = spillArea([ctx.ref], f.id)
  if (area.r1 === area.r2 && area.c1 === area.c2) return area
  const m = /^(TRANSPOSE|SORT)\((.*)\)$/i.exec(f.text)
  const r = m && plainRef(m[2], f.sheet, model(ctx).sheets)
  if (!r || r.kind !== 'range') return area
  const h = r.r2 - r.r1 + 1, w = r.c2 - r.c1 + 1
  const [rows, cols] = m![1].toUpperCase() === 'TRANSPOSE' ? [w, h] : [h, w]
  return { ...area, r2: Math.max(area.r2, area.r1 + rows - 1), c2: Math.max(area.c2, area.c1 + cols - 1) }
}

/**
 * The smallest area a top-level TRANSPOSE / SORT / SORTBY / UNIQUE / FILTER over an explicit range
 * must spill into (exact for TRANSPOSE / SORT / SORTBY; one row of the source's width for UNIQUE /
 * FILTER). Used only for SELF-circularity; otherwise just the formula's cell.
 */
function minimalResultBox(ctx: KnownBugContext, f: FormulaInfo): Rect {
  const [ar, ac] = parseA1(f.id.slice(f.id.indexOf('!') + 1))
  const box: Rect = { sheet: f.sheet, r1: ar, c1: ac, r2: ar, c2: ac, kind: 'area' }
  const m = /^(TRANSPOSE|SORT|SORTBY|UNIQUE|FILTER)\((.*)\)$/i.exec(f.text)
  const args = m && splitArgs(m[2] + ')', 0)
  const r = args && plainRef(args[0], f.sheet, model(ctx).sheets)
  if (!r || r.kind !== 'range') return box
  const h = r.r2 - r.r1 + 1, w = r.c2 - r.c1 + 1
  const fn = m![1].toUpperCase()
  const [rows, cols] = fn === 'TRANSPOSE' ? [w, h] : fn === 'SORT' || fn === 'SORTBY' ? [h, w] : [1, w]
  return { ...box, r2: ar + rows - 1, c2: ac + cols - 1 }
}

/**
 * The box the formula's CORRECTED result (v1 re-evaluating it with its known bugs neutralised)
 * would spill into from its own cell; just the cell for a scalar or when evaluation fails.
 */
function correctedBox(ctx: KnownBugContext, f: FormulaInfo): Rect {
  const [ar, ac] = parseA1(f.id.slice(f.id.indexOf('!') + 1))
  const box: Rect = { sheet: f.sheet, r1: ar, c1: ac, r2: ar, c2: ac, kind: 'area' }
  const v = correctedEval(ctx.refWb, f.text, f.sheet, ar, ac, rewriteContext(ctx, f.sheet))
  if (!Array.isArray(v) || !v.length) return box
  return { ...box, r2: ar + v.length - 1, c2: ac + ((v[0] as unknown[]).length || 1) - 1 }
}

const intersects = (a: Rect, b: Rect) => a.sheet === b.sheet && a.r1 <= b.r2 && b.r1 <= a.r2 && a.c1 <= b.c2 && b.c1 <= a.c2

/**
 * Targets of INDIRECT calls with a COMPUTED A1 argument (e.g. INDIRECT("C"&6)): the argument is
 * evaluated by v1's own engine at the formula's cell; only a plain A1 reference counts (no R1C1 flag).
 */
function computedIndirectRects(ctx: KnownBugContext, f: FormulaInfo): Rect[] {
  const engine = ctx.refWb.engine as { evaluate?: (f: string, sheetId: string, at: { row: number; col: number }) => unknown } | null
  if (!engine?.evaluate) return []
  const out: Rect[] = []
  const [row, col] = parseA1(f.id.slice(f.id.indexOf('!') + 1))
  const sheets = ctx.ref.sheets.map((s) => ({ name: s.name }))
  for (const m of f.text.matchAll(/\bINDIRECT\(/gi)) {
    const args = splitArgs(f.text, m.index! + m[0].length)
    if (!args || args.length !== 1 || /^\s*"[^"]*"\s*$/.test(args[0])) continue
    let v: unknown
    try {
      v = engine.evaluate(args[0], ctx.refWb.sheets[f.sheet].id, { row, col })
    } catch {
      continue
    }
    const r = typeof v === 'string' ? plainRef(v, f.sheet, sheets) : null
    if (r) out.push({ ...r, kind: 'dynamic' })
  }
  return out
}

KNOWN_REFERENCE_BUGS.push({
  id: 'v1-dynamic-self-reference',
  explanation:
    "A formula whose dynamic range (OFFSET / INDEX / INDIRECT target) covers its own cell or its own spill area — " +
    'e.g. C6 =OFFSET(B3,1,1,3,2)+C$4 reads C4:D6, E2 =OFFSET(D2,0,0,2,2) — is a circular reference: Excel and live ' +
    'give 0 and do not spill. v1 reads its own stale value and spills (v1 incremental and v1 rebuild even disagree). ' +
    'Seeds: formulas (same text in both cores) that live flags in engine.getCircularReferences() and whose statically ' +
    "known dynamic target (literal-argument OFFSET / INDEX / INDIRECT) covers the formula's cell or v1's spill area " +
    'of it; plus mutual spill cycles (e.g. E1 =INDEX($D$2:E4,2) vs C2 =TRANSPOSE(D$1:F2)) where BOTH anchors are ' +
    "flagged circular in live, one uses a dynamic target, and each one's references cover the other's area. Explains " +
    'value / spill differences of seeds, their spill cells (either core) and their (transitive) dependents.',
  repro: [
    { k: 'set', s: 0, r: 4, c: 6, v: '19' },
    { k: 'set', s: 0, r: 5, c: 2, v: '=OFFSET(B3,1,1,3,2)+C$4' }
  ],
  explains(ctx, d) {
    const cell = cellOf(d, ctx)
    if (!cell) return false
    const circ = ctx.liveCircular
    if (!circ || !circ.size) return false
    const m = model(ctx)
    let affected = m.affected.get(this.id)
    if (!affected) {
      const snaps = [ctx.ref, ctx.live]
      const cand = m.formulas.filter((f) => circ.has(f.id) && cellAt(ctx.ref, f.id)?.f === f.text && cellAt(ctx.live, f.id)?.f === f.text)
      const dyn = new Map<string, Rect[]>()
      for (const f of cand) dyn.set(f.id, [...f.rects.filter((r) => r.kind === 'dynamic'), ...indexRects(f.text, f.sheet, m.sheets), ...computedIndirectRects(ctx, f)])
      const seeds = new Set<string>()
      for (const f of cand) {
        const own = [spillArea([ctx.ref], f.id), correctedBox(ctx, f)]
        if (dyn.get(f.id)!.some((r) => own.some((o) => intersects(r, o)))) seeds.add(f.id)
      }
      // Mutual spill cycles: both flagged circular in live, one side dynamic, each covers the other.
      for (const a of cand) {
        for (const b of cand) {
          if (a.id === b.id || (seeds.has(a.id) && seeds.has(b.id))) continue
          const ra = [...a.rects, ...dyn.get(a.id)!], rb = [...b.rects, ...dyn.get(b.id)!]
          if (!dyn.get(a.id)!.length && !dyn.get(b.id)!.length) continue
          const areaA = spillArea(snaps, a.id), areaB = spillArea(snaps, b.id)
          if (ra.some((r) => intersects(r, areaB)) && rb.some((r) => intersects(r, areaA))) {
            seeds.add(a.id)
            seeds.add(b.id)
          }
        }
      }
      m.affected.set('seeds:' + this.id, seeds)
      m.affected.set(this.id, (affected = closure(ctx, seeds)))
    }
    return affected.has(cell) && cellTrusted(ctx, cell, true)
  }
})
CIRCULAR_SEEDERS.push(seederOf(KNOWN_REFERENCE_BUGS[KNOWN_REFERENCE_BUGS.length - 1]))

// ---------------------------------------------------------------------------------------------
// 7. Stale dynamic readers (v1 read an OFFSET / INDIRECT target before it settled)
// ---------------------------------------------------------------------------------------------

const DYNAMIC_FN = /\b(OFFSET|INDIRECT)\(/i

/** A cell value / a re-evaluated result reduced to the scalar shown in the anchor cell. */
function anchorScalar(v: unknown): unknown {
  let x = v
  while (Array.isArray(x)) x = x[0]
  if (x && typeof x === 'object') return { error: (x as { code?: string; error?: string }).code ?? (x as { error?: string }).error }
  return x ?? null
}

const sameScalar = (a: unknown, b: unknown) => {
  if (typeof a === 'number' && typeof b === 'number') return sameNumber(a, b)
  return JSON.stringify(a) === JSON.stringify(b)
}

/**
 * Re-evaluate formula `f` with v1's OWN engine against v1's settled state. Returns true if v1's
 * stored result (anchor or spill) differs from live's, while the re-evaluated result equals live's
 * anchor value and, for an array result, every element equals live's cell at that offset.
 */
function reevaluatesToLive(ctx: KnownBugContext, f: FormulaInfo): boolean {
  const engine = ctx.refWb.engine as { evaluate?: (f: string, sheetId: string, at: { row: number; col: number }) => unknown } | null
  if (!engine?.evaluate) return false
  const r = cellAt(ctx.ref, f.id), l = cellAt(ctx.live, f.id)
  if (!r || !l || r.f !== f.text || l.f !== f.text) return false
  const refArea = spillArea([ctx.ref], f.id), liveArea = spillArea([ctx.live], f.id)
  const sameArea = refArea.r2 === liveArea.r2 && refArea.c2 === liveArea.c2
  if (sameScalar(anchorScalar(r.v), anchorScalar(l.v)) && sameArea) {
    // Same anchor and extent: only a differing spill element makes v1's stored result differ.
    let differs = false
    for (let row = refArea.r1; row <= refArea.r2 && !differs; row++)
      for (let col = refArea.c1; col <= refArea.c2 && !differs; col++) {
        const key = `${f.sheet}!${a1(row, col)}`
        differs = !sameScalar(anchorScalar(cellAt(ctx.ref, key)?.v ?? null), anchorScalar(cellAt(ctx.live, key)?.v ?? null))
      }
    if (!differs) return false
  }
  const [row, col] = parseA1(f.id.slice(f.id.indexOf('!') + 1))
  let again: unknown
  try {
    again = engine.evaluate(f.text, ctx.refWb.sheets[f.sheet].id, { row, col })
  } catch {
    return false
  }
  if (!Array.isArray(again)) return sameScalar(anchorScalar(again), anchorScalar(l.v))
  const rows = again as unknown[][]
  if (rows.length - 1 !== liveArea.r2 - liveArea.r1 || (rows[0]?.length ?? 1) - 1 !== liveArea.c2 - liveArea.c1) return false
  for (let i = 0; i < rows.length; i++)
    for (let j = 0; j < rows[i].length; j++) {
      const key = `${f.sheet}!${a1(row + i, col + j)}`
      if (!sameScalar(anchorScalar(rows[i][j]), anchorScalar(cellAt(ctx.live, key)?.v ?? null))) return false
    }
  return true
}

KNOWN_REFERENCE_BUGS.push({
  id: 'v1-stale-dynamic-reader',
  explanation:
    'v1 evaluates OFFSET / INDIRECT readers before their (dynamically found) targets settle — before a later spill round ' +
    'fills the target, or before a cycle the target depends on is zeroed — and keeps the stale result (often its own ' +
    'incremental result even differs from its full rebuild). E.g. D13 =SUM(OFFSET(G6,0,0,3,2)) with G5 =SEQUENCE(4,1): ' +
    'v1 0, Excel and live 9. Seeds: formulas (same text in both cores) containing OFFSET or INDIRECT whose formula, ' +
    "re-evaluated by v1's OWN engine against v1's settled state after the step, gives live's anchor value while v1's " +
    'stored value differs. Explains value / spill differences of seeds, their spill cells and (transitive) dependents.',
  repro: [
    { k: 'set', s: 0, r: 12, c: 3, v: '=SUM(OFFSET(G6,0,0,3,2))' },
    { k: 'set', s: 0, r: 4, c: 6, v: '=SEQUENCE(4,1)' }
  ],
  explains(ctx, d) {
    const cell = cellOf(d, ctx)
    if (!cell) return false
    const m = model(ctx)
    let affected = m.affected.get(this.id)
    if (!affected) {
      const seeds = new Set<string>()
      for (const f of m.formulas) {
        if (!withNames(f.text, m.names, f.sheet).some((t) => DYNAMIC_FN.test(t)) || seeds.has(f.id)) continue
        if (reevaluatesToLive(ctx, f)) seeds.add(f.id)
      }
      m.affected.set(this.id, (affected = closure(ctx, seeds)))
    }
    return affected.has(cell) && cellTrusted(ctx, cell)
  }
})

// ---------------------------------------------------------------------------------------------
// 8. Static spill self-circularity (a spill over the formula's own precedents)
// ---------------------------------------------------------------------------------------------

KNOWN_REFERENCE_BUGS.push({
  id: 'v1-static-spill-self-circularity',
  explanation:
    "A dynamic-array formula whose own cell or spill area lies inside its own (static) precedents — e.g. E9 " +
    '=UNIQUE(F9:$I12) spilling over F9:I12, C1 =UNIQUE(1:2) — is a circular reference: Excel and live give 0 and do not ' +
    'spill; v1 spills stale values. Seeds: formulas (same text in both cores) that live flags in ' +
    "engine.getCircularReferences() and whose static references intersect their own cell or v1's spill area of it. " +
    'Explains value / spill differences of seeds, their spill cells (either core) and (transitive) dependents. NOT ' +
    "formulas that only read a circular formula's potential spill area (those stay failures).",
  repro: [{ k: 'set', s: 0, r: 8, c: 4, v: '=UNIQUE(F9:$I12)' }],
  explains(ctx, d) {
    const cell = cellOf(d, ctx)
    if (!cell) return false
    const circ = ctx.liveCircular
    if (!circ?.size) return false
    const m = model(ctx)
    let affected = m.affected.get(this.id)
    if (!affected) {
      const seeds = new Set<string>()
      for (const f of m.formulas) {
        if (!circ.has(f.id) || seeds.has(f.id) || cellAt(ctx.ref, f.id)?.f !== f.text || cellAt(ctx.live, f.id)?.f !== f.text) continue
        const own = [spillArea([ctx.ref], f.id), minimalResultBox(ctx, f), correctedBox(ctx, f)]
        if (f.rects.some((r) => r.kind !== 'dynamic' && own.some((o) => intersects(r, o)))) seeds.add(f.id)
      }
      // Genuine cycles through ACTUAL v1 spills among formulas live flags circular. (Reading only the potential spill area
      // of a formula that does not spill is NOT a cycle in Excel; such cases stay failures.)
      const cand = m.formulas.filter((f) => circ.has(f.id) && cellAt(ctx.ref, f.id)?.f === f.text && cellAt(ctx.live, f.id)?.f === f.text)
      // Directed graph among them: a -> b when a's references cover b's cell or v1 spill area. Every
      // candidate on a cycle (any length, e.g. D3 -> E10 -> C10 in A9's spill -> A9 -> D3) is a seed.
      const areas = new Map(cand.map((f) => [f.id, fullArea(ctx, f)]))
      const next = new Map(cand.map((a) => [a.id, cand.filter((b) => b.id !== a.id && a.rects.some((r) => intersects(r, areas.get(b.id)!))).map((b) => b.id)]))
      for (const start of cand) {
        const seen = new Set<string>()
        const stack = [...(next.get(start.id) ?? [])]
        while (stack.length) {
          const id = stack.pop()!
          if (id === start.id) {
            seeds.add(start.id)
            break
          }
          if (seen.has(id)) continue
          seen.add(id)
          stack.push(...(next.get(id) ?? []))
        }
      }
      m.affected.set('seeds:' + this.id, seeds)
      m.affected.set(this.id, (affected = closure(ctx, seeds)))
    }
    return affected.has(cell) && cellTrusted(ctx, cell, true)
  }
})
CIRCULAR_SEEDERS.push(seederOf(KNOWN_REFERENCE_BUGS[KNOWN_REFERENCE_BUGS.length - 1]))

// ---------------------------------------------------------------------------------------------
// 9. Spurious v1 circularity through a potential (never realised) spill
// ---------------------------------------------------------------------------------------------

KNOWN_REFERENCE_BUGS.push({
  id: 'v1-spurious-circularity',
  explanation:
    "v1 flags a formula as circular only because it reads the POTENTIAL spill area of a formula that does not spill " +
    '(self-circular or #SPILL!-blocked), e.g. C11 =SUM(C6:$C8) next to the self-circular A8 =TRANSPOSE(C:D): v1 0, ' +
    'Excel and live 14 (Excel derives spill dependencies from actual spills). Seeds: formulas (same text in both ' +
    "cores) in v1's circular set but not live's, whose formula re-evaluated by v1's OWN engine against v1's settled " +
    "state gives live's anchor value. Explains value / spill differences of seeds, their spill cells and dependents.",
  repro: [
    { k: 'set', s: 0, r: 7, c: 0, v: '=TRANSPOSE(C:D)' },
    { k: 'set', s: 0, r: 10, c: 2, v: '=SUM(C6:$C8)' },
    { k: 'set', s: 0, r: 6, c: 2, v: '14' }
  ],
  explains(ctx, d) {
    const cell = cellOf(d, ctx)
    if (!cell) return false
    const m = model(ctx)
    let affected = m.affected.get(this.id)
    if (!affected) {
      const refCirc = circularCells(ctx.refWb)
      const liveCirc = ctx.liveCircular ?? new Set<string>()
      const seeds = new Set<string>()
      for (const f of m.formulas) {
        if (!refCirc.has(f.id) || liveCirc.has(f.id) || seeds.has(f.id)) continue
        if (reevaluatesToLive(ctx, f)) seeds.add(f.id)
      }
      m.affected.set(this.id, (affected = closure(ctx, seeds)))
    }
    return affected.has(cell) && cellTrusted(ctx, cell)
  }
})

// ---------------------------------------------------------------------------------------------
// 10. Normal formatting inside a formatted row / column (Storage fix; Excel behaviour)
// ---------------------------------------------------------------------------------------------

const CELL_ANY_PATH = /^\$\.sheets\[(\d+)\]\.cells\.([A-Z]+)(\d+)(?:\.st)?$/

KNOWN_REFERENCE_BUGS.push({
  id: 'v1-normal-does-not-override-line-style',
  explanation:
    'Excel: formatting a cell back to Normal (a default-restoring style patch, or Clear Formats) inside a row or column ' +
    "that has its own style makes that cell plain — e.g. B5 in a bold column B is no longer bold. v1 left the cell in " +
    "the line style. Live stores the explicit-default style on the cell. Explains ONLY style differences of a cell " +
    "(its .st, or the whole cell when one side is absent) where live's cell holds the explicit-default id " +
    "(wb.styles.isExplicitDefault), v1's effective style at that cell is the (non-default) row/column style, and " +
    'everything else about the cell (value, formula, array range, spill) is the same in both cores.',
  repro: [
    { k: 'lineFmt', s: 0, axis: 'col', i: 1, p: 0 },
    { k: 'set', s: 0, r: 4, c: 1, v: '7' },
    { k: 'restore', s: 0, a: [4, 1, 4, 1], how: 'patch' }
  ],
  explains(ctx, d) {
    // Clear Formats on empty cells of a formatted line is a no-op in v1 (no undo entry) but a real
    // change in live: the history labels differ on exactly that step.
    if (d.path.startsWith('$.history.')) {
      // A formatting step that is a no-op in one core only, because of how each represents Normal
      // on a cell: v1 cannot override a line style (no undo step where live records one), and
      // its resync stand-in for live's explicit default (resync.ts DEFAULT_MARKER) is a real
      // style that Clear Formats removes (an undo step where live records none). Requires a
      // formatting op whose target range holds a Normal cell (style "{}") in either core before
      // or after the step; every other difference of the step must be explained as well.
      const op = ctx.op
      const formatting = op.k === 'fmt' || op.k === 'restore' || (op.k === 'clear' && op.what === 'formats') || (op.k === 'copy' && op.mode === 'formats')
      if (!formatting) return false
      const n = ctx.live.sheets.length
      const sheet = op.k === 'copy' && op.ts >= 0 ? ((op.ts % n) + n) % n : opSheet(op, n)
      const a = op.k === 'copy' ? op.d : op.a
      let [r1, c1, r2, c2] = [Math.min(a[0], a[2]), Math.min(a[1], a[3]), Math.max(a[0], a[2]), Math.max(a[1], a[3])]
      if (op.k === 'copy') {
        const h = Math.abs(op.a[2] - op.a[0]) + 1, w = Math.abs(op.a[3] - op.a[1]) + 1
        r2 = Math.max(r2, r1 + (op.transpose ? w : h) - 1)
        c2 = Math.max(c2, c1 + (op.transpose ? h : w) - 1)
      }
      r1 = Math.max(0, r1)
      c1 = Math.max(0, c1)
      const snaps = [ctx.live, ctx.ref, ctx.liveBefore, ctx.refBefore].filter((x): x is Snapshot => !!x)
      const normal = (sh: number, b: number[]) => {
        for (let r = Math.max(0, b[0]); r <= b[2]; r++)
          for (let c = Math.max(0, b[1]); c <= b[3]; c++) if (snaps.some((x) => (x.sheets[sh]?.cells[a1(r, c)] as { st?: string } | undefined)?.st === '{}')) return true
        return false
      }
      // (for paste formats, the Normal cell may be in the copied source)
      const src = op.k === 'copy' ? [Math.min(op.a[0], op.a[2]), Math.min(op.a[1], op.a[3]), Math.max(op.a[0], op.a[2]), Math.max(op.a[1], op.a[3])] : null
      return normal(sheet, [r1, c1, r2, c2]) || (!!src && normal(opSheet(op, n), src))
    }
    const m = CELL_ANY_PATH.exec(d.path)
    if (!m || !ctx.liveWb) return false
    const i = Number(m[1])
    const row = Number(m[3]) - 1, col = colIndex(m[2])
    const live = ctx.liveWb.sheets[i], ref = ctx.refWb.sheets[i]
    if (!live || !ref) return false
    const lc = live.getCell(row, col)
    if (!lc || !ctx.liveWb.styles.isExplicitDefault(lc.styleId)) return false
    const lineId = ref.rowStyles.get(row) ?? ref.colStyles.get(col)
    if (!lineId) return false
    const lineStyle = JSON.stringify(ctx.refWb.styles.get(lineId))
    if (lineStyle === '{}' || JSON.stringify(ctx.refWb.styles.get(ref.styleIdAt(row, col))) !== lineStyle) return false
    // Only the style may differ.
    const key = m[2] + m[3]
    const strip = (c: unknown) => {
      if (!c || typeof c !== 'object') return { v: null }
      const { st: _st, ...rest } = c as Record<string, unknown>
      return rest
    }
    const r = ctx.ref.sheets[i]?.cells[key], l = ctx.live.sheets[i]?.cells[key]
    return JSON.stringify(strip(r)) === JSON.stringify(strip(l))
  }
})

// ---------------------------------------------------------------------------------------------
// 10c. Cutting a whole CSE array drops its array range in v1 (approved 2026-11-11)
// ---------------------------------------------------------------------------------------------

type ArrayRange = { start: { row: number; col: number }; end: { row: number; col: number } }

KNOWN_REFERENCE_BUGS.push({
  id: 'v1-cut-whole-cse-array-drops-array',
  explanation:
    'Excel and live move a legacy CSE array intact when the whole array is cut and pasted (same formula in every cell, ' +
    'the array range shifted, the values unchanged). v1 drops the array range: the formula becomes a dynamic array ' +
    '(#SPILL! or a spill of its own). Explains ONLY differences (value, spill, array range, or the whole cell) at the ' +
    "destination of a cut whose source fully contains a live CSE array, where live's destination cells hold the " +
    "array's formula with the shifted range and the values the array had before the step, and v1's hold no array " +
    'range; plus v1-only spill cells of those destination anchors.',
  repro: [
    { k: 'cse', s: 0, a: [5, 2, 6, 2], f: 'C1:C2*2' },
    { k: 'move', s: 0, a: [5, 2, 6, 2], ts: -1, r: 0, c: 3 }
  ],
  explains(ctx, d) {
    const op = ctx.op
    const before = ctx.liveBefore
    if (op.k !== 'move' || !before) return false
    // Value, spill, array range or the whole cell — never formula text or style.
    const m = /^\$\.sheets\[(\d+)\]\.cells\.([A-Z]+\d+)(?:\.(?:v|sp|ar)(?:\.[\w.]+)?)?$/.exec(d.path)
    if (!m) return false
    const n = ctx.live.sheets.length
    const src = opSheet(op, n), dst = op.ts < 0 ? src : ((op.ts % n) + n) % n
    const i = Number(m[1])
    if (i !== dst) return false
    const [r1, c1, r2, c2] = [Math.min(op.a[0], op.a[2]), Math.min(op.a[1], op.a[3]), Math.max(op.a[0], op.a[2]), Math.max(op.a[1], op.a[3])]
    const dr = op.r - r1, dc = op.c - c1
    // The live CSE arrays wholly inside the cut source (before the step).
    const arrays: ArrayRange[] = []
    for (const raw of Object.values(before.sheets[src]?.cells ?? {})) {
      const ar = (raw as { ar?: ArrayRange }).ar
      if (ar && ar.start.row >= r1 && ar.end.row <= r2 && ar.start.col >= c1 && ar.end.col <= c2 && !arrays.some((x) => JSON.stringify(x) === JSON.stringify(ar))) arrays.push(ar)
    }
    if (!arrays.length) return false
    const [row, col] = parseA1(m[2])
    for (const ar of arrays) {
      const t = { r1: ar.start.row + dr, c1: ar.start.col + dc, r2: ar.end.row + dr, c2: ar.end.col + dc }
      // Live moved the array intact; v1 holds no array range there.
      let intact = true
      for (let r = t.r1; r <= t.r2 && intact; r++)
        for (let c = t.c1; c <= t.c2 && intact; c++) {
          const lc = ctx.live.sheets[i]?.cells[a1(r, c)] as { v?: unknown; f?: string; ar?: ArrayRange } | undefined
          const rc = ctx.ref.sheets[i]?.cells[a1(r, c)] as { ar?: ArrayRange } | undefined
          const was = before.sheets[src]?.cells[a1(r - dr, c - dc)] as { v?: unknown; f?: string } | undefined
          intact =
            !!lc?.ar && lc.ar.start.row === t.r1 && lc.ar.start.col === t.c1 && lc.ar.end.row === t.r2 && lc.ar.end.col === t.c2 &&
            lc.f !== undefined && lc.f === was?.f && sameScalar(anchorScalar(lc.v ?? null), anchorScalar(was?.v ?? null)) && !rc?.ar
        }
      if (!intact) continue
      if (row >= t.r1 && row <= t.r2 && col >= t.c1 && col <= t.c2) return true
      // A v1-only spill cell of one of the destination anchors.
      const sp = (ctx.ref.sheets[i]?.cells[m[2]] as { sp?: { row: number; col: number } } | undefined)?.sp
      const live = ctx.live.sheets[i]?.cells[m[2]]
      if (sp && !live && sp.row >= t.r1 && sp.row <= t.r2 && sp.col >= t.c1 && sp.col <= t.c2) return true
    }
    return false
  }
})

// ---------------------------------------------------------------------------------------------
// 10d. A row / column insert or delete does not move a CSE array range in v1 (approved 2026-11-11)
// ---------------------------------------------------------------------------------------------

/** The step's band edit: KnownBugContext.bandOp, else the op itself when it is an insert / delete. */
const bandEdit = (ctx: KnownBugContext): Op | undefined => ctx.bandOp ?? (ctx.op.k === 'ins' || ctx.op.k === 'del' ? ctx.op : undefined)

/**
 * Structural condition of v1-arrayRange-not-moved-by-band-edits for one cell ("<sheet>!<A1>"):
 * both cores hold the same formula with an array range there and no spill parent, the ranges
 * differ, live's is exactly v1's moved by the step's band edit (both corners survive it and move),
 * and the cell lies inside live's range. Returns both ranges, or null.
 */
function staleBandArray(ctx: KnownBugContext, id: string): { live: ArrayBox; ref: ArrayBox } | null {
  const band = bandEdit(ctx)
  if (!band || (band.k !== 'ins' && band.k !== 'del')) return null
  const n = ctx.live.sheets.length
  const sheet = Number(id.slice(0, id.indexOf('!')))
  if (sheet !== opSheet(band, n)) return null
  const l = cellAt(ctx.live, id) as (SnapCell & { ar?: ArrayBox }) | undefined
  const r = cellAt(ctx.ref, id) as (SnapCell & { ar?: ArrayBox }) | undefined
  if (!l?.ar || !r?.ar || l.f === undefined || l.f !== r.f || l.sp || r.sp) return null
  const s = afterPos(band, n, sheet, r.ar.start.row, r.ar.start.col), e = afterPos(band, n, sheet, r.ar.end.row, r.ar.end.col)
  if (!s || !e || (s[0] === r.ar.start.row && s[1] === r.ar.start.col && e[0] === r.ar.end.row && e[1] === r.ar.end.col)) return null
  if (l.ar.start.row !== s[0] || l.ar.start.col !== s[1] || l.ar.end.row !== e[0] || l.ar.end.col !== e[1]) return null
  const [row, col] = parseA1(id.slice(id.indexOf('!') + 1))
  return row >= s[0] && row <= e[0] && col >= s[1] && col <= e[1] ? { live: l.ar, ref: r.ar } : null
}

const BAND_CSE_PATH = /^\$\.sheets\[(\d+)\]\.cells\.([A-Z]+\d+)(\.(?:ar(?:\.(?:start|end)(?:\.(?:row|col))?)?|v(?:\.error)?|sp(?:\.row|\.col)?))?$/

// First in the list: the array members' value differences belong to this class, not to clipping.
KNOWN_REFERENCE_BUGS.unshift({
  id: 'v1-arrayRange-not-moved-by-band-edits',
  explanation:
    'Excel and live move a legacy CSE array range with its cells when rows / columns are inserted or deleted outside ' +
    "it (and restore it on undo / redo); v1 moves the member cells but leaves their arrayRange where it was, so the " +
    'members keep a stale box (v1 then spills a stale "anchor" over cells outside the array, or evaluates the members ' +
    'against the old box). Explains ONLY, on the band-edited sheet of an insert / delete (or its undo / redo): an ' +
    "array-range difference on a cell holding the same formula in both cores where live's range is exactly v1's " +
    "moved by the band edit and contains the cell; a value difference on such a cell where live holds the corrected " +
    "result (the array formula evaluated at live's box, Excel fill); a v1-only spill cell inside v1's stale box of " +
    'such a member, empty in live. Dependents go through the cascade check. Every side is resynced from live right ' +
    'after, unless the next op is the undo (then its redo) of that band edit, which is compared first.',
  repro: [
    { k: 'cse', s: 0, a: [9, 3, 10, 3], f: 'D1:D2*2' },
    { k: 'del', s: 0, axis: 'row', at: 8, n: 1 }
  ],
  explains(ctx, d) {
    const m = BAND_CSE_PATH.exec(d.path)
    if (!m || !bandEdit(ctx)) return false
    const id = `${m[1]}!${m[2]}`
    const part = m[3] ?? ''
    if (part.startsWith('.ar')) return !!staleBandArray(ctx, id)
    if (part.startsWith('.v') && staleBandArray(ctx, id)) return cellTrusted(ctx, id)
    // A cell inside v1's stale box but outside live's (a member in neither core): v1 fills or
    // spills the stale box over it. Live must hold the corrected result there: empty or its own
    // formula's corrected result, or the literal that was there before the step (moved).
    const [row, col] = parseA1(m[2])
    if (!staleBoxesOver(ctx, Number(m[1]), row, col).length) return false
    const rc = cellAt(ctx.ref, id) as (SnapCell & { ar?: unknown }) | undefined, lc = cellAt(ctx.live, id) as (SnapCell & { ar?: unknown }) | undefined
    if (rc?.ar || lc?.ar) return false
    if (lc && lc.f === undefined && !lc.sp && lc.v !== null && lc.v !== undefined) {
      const band = bandEdit(ctx)!
      const at = ctx.liveBefore && beforePos(band, ctx.live.sheets.length, Number(m[1]), row, col)
      const was = at ? (ctx.liveBefore!.sheets[Number(m[1])]?.cells[a1(at[0], at[1])] as SnapCell | undefined) : undefined
      if (!was || was.f !== undefined || was.sp || !sameScalar(anchorScalar(was.v), anchorScalar(lc.v))) return false
    }
    return cellTrusted(ctx, id)
  }
})

/** Per step: the stale members (staleBandArray) of the band-edited sheet, with both boxes. */
const staleMemberCache = new WeakMap<KnownBugContext, { live: ArrayBox; ref: ArrayBox }[]>()

function staleMembers(ctx: KnownBugContext): { live: ArrayBox; ref: ArrayBox }[] {
  let list = staleMemberCache.get(ctx)
  if (list) return list
  list = []
  const band = bandEdit(ctx)
  if (band && (band.k === 'ins' || band.k === 'del')) {
    const sheet = opSheet(band, ctx.live.sheets.length)
    const seen = new Set<string>()
    for (const [key, raw] of Object.entries(ctx.ref.sheets[sheet]?.cells ?? {})) {
      if (!(raw as { ar?: unknown }).ar) continue
      const st = staleBandArray(ctx, `${sheet}!${key}`)
      const k = JSON.stringify(st)
      if (st && !seen.has(k)) {
        seen.add(k)
        list.push(st)
      }
    }
  }
  staleMemberCache.set(ctx, list)
  return list
}

const inArrayBox = (b: ArrayBox, row: number, col: number) => row >= b.start.row && row <= b.end.row && col >= b.start.col && col <= b.end.col

/** Stale members whose v1 box covers (row, col) on `sheet` while their live box does not. */
function staleBoxesOver(ctx: KnownBugContext, sheet: number, row: number, col: number): { live: ArrayBox; ref: ArrayBox }[] {
  const band = bandEdit(ctx)
  if (!band || sheet !== opSheet(band, ctx.live.sheets.length)) return []
  return staleMembers(ctx).filter((s) => inArrayBox(s.ref, row, col) && !inArrayBox(s.live, row, col))
}

/**
 * The step's stale v1 boxes (v1-arrayRange-not-moved-by-band-edits) cover a cell outside live's
 * box that is not empty in live (a literal v1 has overwritten with its stale spill, or a formula):
 * v1's own undo of the band edit cannot be trusted to restore it, so the harness resyncs at once
 * instead of comparing the undo first.
 */
export function staleBoxCoversContent(ctx: KnownBugContext): boolean {
  const band = bandEdit(ctx)
  if (!band) return false
  const sheet = opSheet(band, ctx.live.sheets.length)
  for (const s of staleMembers(ctx))
    for (let r = s.ref.start.row; r <= s.ref.end.row; r++)
      for (let c = s.ref.start.col; c <= s.ref.end.col; c++) {
        if (inArrayBox(s.live, r, c)) continue
        const lc = cellAt(ctx.live, `${sheet}!${a1(r, c)}`)
        if (lc && (lc.f !== undefined || lc.sp || (lc.v !== null && lc.v !== undefined))) return true
      }
  return false
}

// ---------------------------------------------------------------------------------------------
// 10b. Cut / paste drops a cell's inherited row / column style (approved 2026-11-11)
// ---------------------------------------------------------------------------------------------

KNOWN_REFERENCE_BUGS.push({
  id: 'v1-cut-drops-inherited-line-style',
  explanation:
    "Excel: cutting a cell moves its DISPLAYED format, including the format it inherits from a formatted row or " +
    'column. E.g. row 2 filled, B2 holding a value but no style of its own (moved there by a sort): cut A2:B3 -> A4, ' +
    'and B4 is filled in Excel and live. v1 moves only the style stored on the cell. Explains ONLY style differences ' +
    "(.st, or the whole cell when one side is absent) of a cut's destination cells where live's style is the source " +
    "cell's effective style before the step (own, else row, else column style), v1's is the source cell's own style " +
    'before the step, and everything else about the cell (value, formula, array range, spill) is the same.',
  repro: [
    { k: 'set', s: 0, r: 2, c: 1, v: 'z' },
    { k: 'set', s: 0, r: 1, c: 1, v: 'a' },
    { k: 'lineFmt', s: 0, axis: 'row', i: 1, p: 1 },
    { k: 'sort', s: 0, a: [0, 0, 6, 6], keys: [{ col: 1 }] },
    { k: 'move', s: 0, a: [1, 0, 2, 1], ts: -1, r: 3, c: 0 }
  ],
  explains(ctx, d) {
    const op = ctx.op
    const m = CELL_ANY_PATH.exec(d.path)
    if (op.k !== 'move' || !m || !ctx.liveBefore || !ctx.refBefore) return false
    const n = ctx.live.sheets.length
    const i = Number(m[1])
    const src = opSheet(op, n), dst = op.ts < 0 ? src : ((op.ts % n) + n) % n
    if (i !== dst) return false
    const row = Number(m[3]) - 1, col = colIndex(m[2])
    const [r1, c1, r2, c2] = [Math.min(op.a[0], op.a[2]), Math.min(op.a[1], op.a[3]), Math.max(op.a[0], op.a[2]), Math.max(op.a[1], op.a[3])]
    if (row < op.r || col < op.c || row > op.r + r2 - r1 || col > op.c + c2 - c1) return false
    const from = a1(r1 + row - op.r, c1 + col - op.c)
    type S = { cells: Record<string, { st?: string }>; rows: Record<string, { st?: string }>; cols: Record<string, { st?: string }> }
    const lb = ctx.liveBefore.sheets[src] as unknown as S | undefined, rb = ctx.refBefore.sheets[src] as unknown as S | undefined
    if (!lb || !rb) return false
    const [fr, fc] = parseA1(from)
    const effective = lb.cells[from]?.st ?? lb.rows[fr]?.st ?? lb.cols[fc]?.st
    const own = rb.cells[from]?.st
    const key = m[2] + m[3]
    const lc = ctx.live.sheets[i]?.cells[key] as Record<string, unknown> | undefined, rc = ctx.ref.sheets[i]?.cells[key] as Record<string, unknown> | undefined
    if (!effective || effective === own || lc?.st !== effective || rc?.st !== own) return false
    const strip = (c: Record<string, unknown> | undefined) => {
      const { st: _st, ...rest } = c ?? { v: null }
      return JSON.stringify(rest)
    }
    return strip(lc) === strip(rc)
  }
})

// ---------------------------------------------------------------------------------------------
// 10d. Copy / paste drops a cell's inherited row / column style (approved 2026-11-12)
// ---------------------------------------------------------------------------------------------

type LineSnap = { cells: Record<string, { st?: string }>; rows: Record<string, { st?: string }>; cols: Record<string, { st?: string }> }

const copyDropsLineStyle: KnownReferenceBug = {
  id: 'v1-copy-drops-inherited-line-style',
  explanation:
    "Excel: copying a cell copies its DISPLAYED format, including the format it inherits from a formatted row or " +
    'column (the copy counterpart of v1-cut-drops-inherited-line-style). E.g. row 2 filled, A2 =SEQUENCE(1,2) spilling ' +
    'into B2 (no style of its own): copy B2 -> D5 (all or formats), and D5 is filled in Excel and live. v1 pastes only the style ' +
    "stored on the cell. Explains ONLY, on a paste-all / paste-formats step, a destination cell's style (.st, or the " +
    "whole cell when one side has nothing but a style) where live's style is the mapped source cell's effective style " +
    "before the step (own, else row, else column; not Normal), v1's is that cell's own style before the step (the same " +
    'in both cores), and the two differ. When v1 then changed nothing at all it records no undo step where live ' +
    "records 'Paste': that history difference is explained too, only together with such a style difference.",
  repro: [
    { k: 'lineFmt', s: 0, axis: 'row', i: 1, p: 1 },
    { k: 'set', s: 0, r: 1, c: 0, v: '=SEQUENCE(1,2)' },
    { k: 'copy', s: 0, a: [1, 1, 1, 1], ts: -1, d: [4, 3, 4, 3], mode: 'all' }
  ],
  explains(ctx, d) {
    const op = ctx.op
    if (op.k !== 'copy' || (op.mode !== 'all' && op.mode !== 'formats') || !ctx.liveBefore || !ctx.refBefore) return false
    if (d.path.startsWith('$.history.')) {
      // v1's paste was a no-op (its history is exactly as before), live's recorded the paste, and
      // a style difference of this step is this entry's.
      if (JSON.stringify(ctx.ref.history) !== JSON.stringify(ctx.refBefore.history) || ctx.live.history.undoLabel !== 'Paste') return false
      return ctx.diffs.some((e) => !e.path.startsWith('$.history.') && copyDropsLineStyle.explains(ctx, e))
    }
    const m = CELL_ANY_PATH.exec(d.path)
    if (!m) return false
    const n = ctx.live.sheets.length
    const i = Number(m[1])
    const row = Number(m[3]) - 1, col = colIndex(m[2])
    const src = pasteSource(op, n, i, row, col)
    if (!src) return false
    const [ss, from] = src.split('!')
    const lb = ctx.liveBefore.sheets[Number(ss)] as unknown as LineSnap | undefined, rb = ctx.refBefore.sheets[Number(ss)] as unknown as LineSnap | undefined
    if (!lb || !rb) return false
    const [fr, fc] = parseA1(from)
    const own = rb.cells[from]?.st
    if (lb.cells[from]?.st !== own) return false
    const effective = own ?? lb.rows[fr]?.st ?? lb.cols[fc]?.st
    if (!effective || effective === '{}' || effective === own) return false
    const key = m[2] + m[3]
    const lc = ctx.live.sheets[i]?.cells[key] as Record<string, unknown> | undefined, rc = ctx.ref.sheets[i]?.cells[key] as Record<string, unknown> | undefined
    if (lc?.st !== effective || rc?.st !== own) return false
    if (d.path.endsWith('.st')) return true
    // a whole-cell difference: one side is absent, the other holds nothing but that style
    const bare = (c: Record<string, unknown> | undefined) => !c || (Object.keys(c).every((k) => k === 'v' || k === 'st') && (c.v === null || c.v === undefined))
    return bare(lc) && bare(rc) && (!lc || !rc)
  }
}
KNOWN_REFERENCE_BUGS.push(copyDropsLineStyle)

// ---------------------------------------------------------------------------------------------
// 10e. Whole-line formatting patches a cell's OWN style in v1 (approved 2026-11-12)
// ---------------------------------------------------------------------------------------------

/** A snapshot cell's displayed style: own, else row, else column ('{}' = Normal). */
const shownStyle = (snap: Snapshot | undefined, sheet: number, key: string, row: number, col: number) => {
  const s = snap?.sheets[sheet] as unknown as LineSnap | undefined
  return s?.cells[key]?.st ?? s?.rows[row]?.st ?? s?.cols[col]?.st ?? '{}'
}
const patched = (st: string, patch: CellStyle) => stableStyle(mergeStyle(JSON.parse(st) as CellStyle, patch))

const lineFormatDropsStyle: KnownReferenceBug = {
  id: 'v1-line-format-drops-inherited-line-style',
  explanation:
    'Excel: formatting a whole row / column applies the format to what each existing cell of the line DISPLAYS. E.g. ' +
    'row 6 bold, B6 =SEQUENCE(1,3) spilling into C6:D6 (no format of their own), fill column C green: C6 is bold and ' +
    "green in Excel and live. v1 patches only the cell's own style, so C6 loses the row's bold. Explains ONLY, on a " +
    "whole-line format step, a style difference of a cell in that line that existed in v1 before the step, where both " +
    "cores displayed the same style before it, live now displays that style patched, and v1's style is its own style " +
    'before the step patched (and differs). A one-sided cell also needs the rest of it (value, spill) explained by ' +
    'another entry.',
  repro: [
    { k: 'lineFmt', s: 0, axis: 'row', i: 5, p: 0 },
    { k: 'set', s: 0, r: 5, c: 1, v: '=SEQUENCE(1,3)' },
    { k: 'lineFmt', s: 0, axis: 'col', i: 2, p: 1 }
  ],
  explains(ctx, d) {
    const op = ctx.op
    if (op.k !== 'lineFmt' || !ctx.liveBefore || !ctx.refBefore) return false
    const m = CELL_ANY_PATH.exec(d.path)
    if (!m) return false
    const i = Number(m[1]), key = m[2] + m[3]
    const row = Number(m[3]) - 1, col = colIndex(m[2])
    if (i !== opSheet(op, ctx.live.sheets.length) || (op.axis === 'row' ? row : col) !== op.i) return false
    const before = shownStyle(ctx.liveBefore, i, key, row, col)
    if (shownStyle(ctx.refBefore, i, key, row, col) !== before) return false
    const own = (ctx.refBefore.sheets[i] as unknown as LineSnap | undefined)?.cells[key]
    if (!own) return false
    const patch = LINE_PATCHES[op.p % LINE_PATCHES.length] as CellStyle
    const want = patched(before, patch), v1 = patched(own.st ?? '{}', patch)
    if (want === v1 || shownStyle(ctx.live, i, key, row, col) !== want || shownStyle(ctx.ref, i, key, row, col) !== v1) return false
    if (d.path.endsWith('.st')) return true
    // a whole cell present in v1 only: the rest of it must be another entry's
    const rc = cellAt(ctx.ref, `${i}!${key}`) as Record<string, unknown> | undefined
    if (!rc || cellAt(ctx.live, `${i}!${key}`)) return false
    const { st: _st, ...rest } = rc
    if ((rest.v === null || rest.v === undefined) && !rest.sp && Object.keys(rest).every((k) => k === 'v')) return true
    const part: DiffEntry = { ...d, ref: rest }
    return KNOWN_REFERENCE_BUGS.some((b) => b !== lineFormatDropsStyle && b.explains(ctx, part))
  }
}
KNOWN_REFERENCE_BUGS.push(lineFormatDropsStyle)

// ---------------------------------------------------------------------------------------------
// Row / column shifts (insert / delete): position mapping between the states before and after
// ---------------------------------------------------------------------------------------------

export const opSheet = (op: Op, sheetCount: number) => ('s' in op ? ((op.s % sheetCount) + sheetCount) % sheetCount : -1)

/** Position BEFORE an ins / del step of a cell AFTER it; null for a freshly inserted cell. */
export function beforePos(op: Op, sheetCount: number, sheet: number, row: number, col: number): [number, number] | null {
  if ((op.k !== 'ins' && op.k !== 'del') || sheet !== opSheet(op, sheetCount)) return [row, col]
  const p = op.axis === 'row' ? row : col
  let q = p
  if (op.k === 'ins') {
    if (p >= op.at + op.n) q = p - op.n
    else if (p >= op.at) return null
  } else if (p >= op.at) q = p + op.n
  return op.axis === 'row' ? [q, col] : [row, q]
}

/** Position AFTER an ins / del step of a cell BEFORE it; null for a deleted cell. */
export function afterPos(op: Op, sheetCount: number, sheet: number, row: number, col: number): [number, number] | null {
  if ((op.k !== 'ins' && op.k !== 'del') || sheet !== opSheet(op, sheetCount)) return [row, col]
  const p = op.axis === 'row' ? row : col
  let q = p
  if (op.k === 'ins') {
    if (p >= op.at) q = p + op.n
  } else if (p >= op.at + op.n) q = p - op.n
  else if (p >= op.at) return null
  return op.axis === 'row' ? [q, col] : [row, q]
}

const staticRects = (rects: Rect[]) => rects.filter((r) => r.kind !== 'dynamic')

// ---------------------------------------------------------------------------------------------
// 11. Stale result after a delete shrinks or snaps a formula's range
// ---------------------------------------------------------------------------------------------

KNOWN_REFERENCE_BUGS.push({
  id: 'v1-stale-after-shrinking-delete',
  explanation:
    'When a row / column delete shrinks (or snaps the end of) a range a formula references, v1 rewrites the formula ' +
    'text but does not recalculate it, keeping the result over the old, larger range. E.g. F2=20, D9 =SUM($E$2:F2,$D7); ' +
    'delete cols B:C, then D:F: both cores show B9 =SUM($C$2:C2,$B7), v1 keeps 20, Excel and live give 0. Seeds (delete ' +
    'steps only): formulas (same text in both cores) whose text changed in this step and one of whose static ranges got ' +
    "smaller along the deleted axis, and whose formula re-evaluated by v1's OWN engine on v1's settled state gives live's " +
    'result. Explains value / spill differences of seeds, their spill cells and (transitive) dependents.',
  repro: [
    { k: 'set', s: 0, r: 1, c: 5, v: '20' },
    { k: 'set', s: 0, r: 8, c: 3, v: '=SUM($E$2:F2,$D7)' },
    { k: 'del', s: 0, axis: 'col', at: 1, n: 2 },
    { k: 'del', s: 0, axis: 'col', at: 3, n: 3 }
  ],
  explains(ctx, d) {
    const cell = cellOf(d, ctx)
    const op = ctx.op
    if (!cell || op.k !== 'del' || !ctx.refBefore) return false
    const m = model(ctx)
    let affected = m.affected.get(this.id)
    if (!affected) {
      const seeds = new Set<string>()
      const n = ctx.ref.sheets.length
      for (const f of m.formulas) {
        const [row, col] = parseA1(f.id.slice(f.id.indexOf('!') + 1))
        const at = beforePos(op, n, f.sheet, row, col)
        const before = at && (ctx.refBefore.sheets[f.sheet]?.cells[a1(at[0], at[1])] as SnapCell | undefined)?.f
        if (!before || before === f.text) continue
        const was = staticRects(formulaRects(before, f.sheet, m.sheets, m.names)), now = staticRects(f.rects)
        if (was.length !== now.length) continue
        const span = (r: Rect) => (op.axis === 'row' ? r.r2 - r.r1 : r.c2 - r.c1)
        const shrunk = now.some((r, i) => r.sheet === opSheet(op, n) && was[i].sheet === r.sheet && span(r) < span(was[i]))
        if (shrunk && reevaluatesToLive(ctx, f)) seeds.add(f.id)
      }
      m.affected.set(this.id, (affected = closure(ctx, seeds)))
    }
    return affected.has(cell) && cellTrusted(ctx, cell)
  }
})

// ---------------------------------------------------------------------------------------------
// 11b. Stale 3D reader after a band edit on a sheet of its span (approved 2026-11-12)
// ---------------------------------------------------------------------------------------------

/** 3D sheet spans (`First:Last!`) of a formula text: pairs of sheet names, quotes removed. */
function threeDSpans(text: string): [string, string][] {
  const out: [string, string][] = []
  const name = String.raw`(?:'(?:[^']|'')+'|[A-Za-z_À-￿][\w.À-￿]*)`
  const re = new RegExp(`(${name}):(${name})!`, 'g')
  const unq = (s: string) => (s.startsWith("'") ? s.slice(1, -1).replace(/''/g, "'") : s).toLowerCase()
  for (const m of text.matchAll(re)) out.push([unq(m[1]), unq(m[2])])
  return out
}

KNOWN_REFERENCE_BUGS.push({
  id: 'v1-stale-3d-reader-after-band-edit',
  explanation:
    'Excel does not adjust a 3D reference (Sheet1:Sheet3!B2) for a row / column insert or delete on one sheet of its ' +
    "span, and reads whatever the cells there hold afterwards (engine rule 10). v1 keeps the formula's old result. " +
    'E.g. Sheet2 added, B2 = 8, H12 =MAX(Sheet1:Sheet2!B2), delete column B: both cores show G12 =MAX(Sheet1:Sheet2!B2), ' +
    'v1 keeps 8, Excel and live give 0. Seeds (insert / delete steps and their undo / redo): formulas (same text in ' +
    "both cores) with a 3D reference whose span includes the band-edited sheet, whose formula re-evaluated by v1's OWN " +
    "engine on v1's settled state gives live's result. Explains value / spill differences of seeds, their spill cells " +
    'and (transitive) dependents.',
  repro: [
    { k: 'addSheet', name: 'Sheet2' },
    { k: 'set', s: 0, r: 1, c: 1, v: '8' },
    { k: 'set', s: 0, r: 11, c: 7, v: '=MAX(Sheet1:Sheet2!B2)' },
    { k: 'del', s: 0, axis: 'col', at: 1, n: 1 }
  ],
  explains(ctx, d) {
    const cell = cellOf(d, ctx)
    const band = bandEdit(ctx)
    if (!cell || !band) return false
    const m = model(ctx)
    let affected = m.affected.get(this.id)
    if (!affected) {
      const seeds = new Set<string>()
      const sheets = ctx.ref.sheets.map((s) => String((s as { name?: string }).name ?? '').toLowerCase())
      const edited = opSheet(band, sheets.length)
      for (const f of m.formulas) {
        const l = cellAt(ctx.live, f.id)
        if (!l || l.f !== f.text) continue
        const spans = threeDSpans(f.text).some(([a, b]) => {
          const i = sheets.indexOf(a), j = sheets.indexOf(b)
          return i >= 0 && j >= 0 && edited >= Math.min(i, j) && edited <= Math.max(i, j)
        })
        if (spans && reevaluatesToLive(ctx, f)) seeds.add(f.id)
      }
      m.affected.set(this.id, (affected = closure(ctx, seeds)))
    }
    return affected.has(cell) && cellTrusted(ctx, cell)
  }
})

// ---------------------------------------------------------------------------------------------
// 11c. Paste values drops empty-text results (approved 2026-11-12)
// ---------------------------------------------------------------------------------------------

/**
 * For a copy / paste `op`, the source cell ("<sheet>!<A1>") pasted at (sheet, row, col), or null
 * when the cell is outside the pasted area (the destination tiles the source when it is a multiple
 * of it, as the paste command does; a transposed paste swaps rows and columns).
 */
function pasteSource(op: Op, n: number, sheet: number, row: number, col: number): string | null {
  if (op.k !== 'copy') return null
  const src = opSheet(op, n), dst = op.ts < 0 ? src : ((op.ts % n) + n) % n
  if (sheet !== dst) return null
  const r1 = Math.min(op.a[0], op.a[2]), c1 = Math.min(op.a[1], op.a[3])
  const sh = Math.abs(op.a[2] - op.a[0]) + 1, sw = Math.abs(op.a[3] - op.a[1]) + 1
  const [h, w] = op.transpose ? [sw, sh] : [sh, sw]
  const d1 = Math.min(op.d[0], op.d[2]), e1 = Math.min(op.d[1], op.d[3])
  const dh = Math.abs(op.d[2] - op.d[0]) + 1, dw = Math.abs(op.d[3] - op.d[1]) + 1
  const th = dh % h === 0 ? dh : h, tw = dw % w === 0 ? dw : w
  const i = row - d1, j = col - e1
  if (i < 0 || j < 0 || i >= th || j >= tw) return null
  const [si, sj] = op.transpose ? [j % w, i % h] : [i % h, j % w]
  return `${src}!${a1(r1 + si, c1 + sj)}`
}

const pasteEmptyText: KnownReferenceBug = {
  id: 'v1-paste-values-drops-empty-text',
  explanation:
    'Excel: Paste Values of a cell whose value is empty text (e.g. =IFERROR("","err") or ="") writes an empty-text ' +
    'cell (ISBLANK is FALSE, COUNTA counts it). Live does; v1 writes nothing there. E.g. D3 =IFERROR("","err"), copy ' +
    "D3:E3 -> C4:F7 (values): live holds '' in C4, E4, C5, ..., v1 leaves them empty. Explains ONLY, on a values paste, " +
    "a destination cell where live holds a literal '' (no formula, no spill), v1 holds no value, and the source cell " +
    "mapped to it held the value '' in live before the step. When the paste writes nothing but such cells v1 also " +
    "records no undo step where live records 'Paste': that history difference is explained too (approved 2026-11-12), " +
    "only when v1's history is exactly as before the step and a cell difference of the step is this entry's.",
  repro: [
    { k: 'set', s: 0, r: 2, c: 3, v: '=IFERROR("","err")' },
    { k: 'set', s: 0, r: 2, c: 4, v: '5' },
    { k: 'copy', s: 0, a: [2, 3, 2, 4], ts: -1, d: [3, 2, 6, 5], mode: 'values' }
  ],
  explains(ctx, d) {
    const op = ctx.op
    if (op.k !== 'copy' || op.mode !== 'values' || !ctx.liveBefore) return false
    if (d.path.startsWith('$.history.')) {
      // v1's paste was a no-op (its history is exactly as before), live's recorded it
      if (!ctx.refBefore || JSON.stringify(ctx.ref.history) !== JSON.stringify(ctx.refBefore.history) || ctx.live.history.undoLabel !== 'Paste') return false
      return ctx.diffs.some((e) => !e.path.startsWith('$.history.') && pasteEmptyText.explains(ctx, e))
    }
    const m = /^\$\.sheets\[(\d+)\]\.cells\.([A-Z]+\d+)(\.v)?$/.exec(d.path)
    if (!m) return false
    const sheet = Number(m[1])
    const id = `${sheet}!${m[2]}`
    const l = cellAt(ctx.live, id), r = cellAt(ctx.ref, id)
    if (!l || l.v !== '' || l.f !== undefined || l.sp) return false
    if (r && ((r.v !== null && r.v !== undefined) || r.f !== undefined || r.sp)) return false
    // a whole-cell difference only when v1 has no cell at all, else only the value differs
    if (!m[3] && r) return false
    const [row, col] = parseA1(m[2])
    const src = pasteSource(op, ctx.live.sheets.length, sheet, row, col)
    return !!src && cellAt(ctx.liveBefore, src)?.v === ''
  }
}
KNOWN_REFERENCE_BUGS.push(pasteEmptyText)

// ---------------------------------------------------------------------------------------------
// 11d. Copy / paste of a whole CSE array pastes loose formulas in v1 (approved 2026-11-12)
// ---------------------------------------------------------------------------------------------

/**
 * For a (non-transposed) formulas / all paste: the destination box of a live CSE array lying wholly
 * inside the copied source (before the step), shifted to each tile, that contains `id`, when live
 * holds it there as an array (every member: one formula, exactly that box) and v1 holds no array
 * range at `id`. Null otherwise.
 */
function pastedCseArray(ctx: KnownBugContext, id: string): ArrayBox | null {
  const op = ctx.op, before = ctx.liveBefore
  if (op.k !== 'copy' || op.transpose || (op.mode !== 'all' && op.mode !== 'formulas') || !before) return null
  const n = ctx.live.sheets.length
  const sheet = Number(id.slice(0, id.indexOf('!')))
  const src = opSheet(op, n), dst = op.ts < 0 ? src : ((op.ts % n) + n) % n
  if (sheet !== dst || (cellAt(ctx.ref, id) as { ar?: unknown } | undefined)?.ar) return null
  const r1 = Math.min(op.a[0], op.a[2]), c1 = Math.min(op.a[1], op.a[3]), r2 = Math.max(op.a[0], op.a[2]), c2 = Math.max(op.a[1], op.a[3])
  const h = r2 - r1 + 1, w = c2 - c1 + 1
  const d1 = Math.min(op.d[0], op.d[2]), e1 = Math.min(op.d[1], op.d[3])
  const dh = Math.abs(op.d[2] - op.d[0]) + 1, dw = Math.abs(op.d[3] - op.d[1]) + 1
  const th = dh % h === 0 ? dh / h : 1, tw = dw % w === 0 ? dw / w : 1
  const [row, col] = parseA1(id.slice(id.indexOf('!') + 1))
  const live = (ctx.live.sheets[sheet]?.cells ?? {}) as Record<string, SnapCell & { ar?: ArrayBox }>
  const seen = new Set<string>()
  for (const raw of Object.values(before.sheets[src]?.cells ?? {})) {
    const ar = (raw as { ar?: ArrayBox }).ar
    if (!ar || ar.start.row < r1 || ar.end.row > r2 || ar.start.col < c1 || ar.end.col > c2) continue
    const key = JSON.stringify(ar)
    if (seen.has(key)) continue
    seen.add(key)
    for (let ti = 0; ti < th; ti++)
      for (let tj = 0; tj < tw; tj++) {
        const dr = d1 + ti * h - r1, dc = e1 + tj * w - c1
        const t: ArrayBox = { start: { row: ar.start.row + dr, col: ar.start.col + dc }, end: { row: ar.end.row + dr, col: ar.end.col + dc } }
        if (!inArrayBox(t, row, col)) continue
        const f = live[a1(t.start.row, t.start.col)]?.f
        let intact = f !== undefined
        for (let r = t.start.row; r <= t.end.row && intact; r++)
          for (let c = t.start.col; c <= t.end.col && intact; c++) {
            const lc = live[a1(r, c)]
            intact = !!lc && lc.f === f && !lc.sp && JSON.stringify(lc.ar) === JSON.stringify(t)
          }
        if (intact) return t
      }
  }
  return null
}

const PASTE_CSE_PATH = /^\$\.sheets\[(\d+)\]\.cells\.([A-Z]+\d+)(\.(?:ar(?:\.[\w.]+)?|v(?:\.error)?|sp(?:\.row|\.col)?))?$/

KNOWN_REFERENCE_BUGS.push({
  id: 'v1-paste-drops-cse-array',
  explanation:
    'Excel: copying a whole legacy (CSE) array and pasting it (formulas or all) pastes an array formula: every cell ' +
    "of the shifted box holds the (translated) formula and the shifted array range. Live does; v1 pastes loose " +
    'formulas with no array range (#SPILL!, a dynamic spill, or a single-cell result). E.g. {=B1:B2*2} in B7:B8, ' +
    "copy B7:B8 -> F12: live {=F6:F7*2} in F12:F13, v1 F12 #SPILL!. Explains ONLY, at the destination of such a paste " +
    "(each tile), where live holds the array intact and v1 holds no array range: array-range differences; value " +
    "differences (and whole cells absent in v1) where live holds the corrected result (the array formula evaluated at " +
    "live's box, Excel fill); and v1-only spill cells of v1 anchors inside that box. Never formula text or styles.",
  repro: [
    { k: 'cse', s: 0, a: [6, 1, 7, 1], f: 'B1:B2*2' },
    { k: 'copy', s: 0, a: [6, 1, 7, 1], ts: -1, d: [11, 5, 11, 5], mode: 'all' }
  ],
  explains(ctx, d) {
    if (ctx.op.k !== 'copy') return false
    const m = PASTE_CSE_PATH.exec(d.path)
    if (!m) return false
    const id = `${m[1]}!${m[2]}`
    const part = m[3] ?? ''
    if (pastedCseArray(ctx, id)) {
      if (part.startsWith('.ar')) return true
      if (part.startsWith('.sp')) return true
      // value, or the whole cell (absent / different in v1): live must hold the corrected result
      if (!part) {
        const r = cellAt(ctx.ref, id) as (SnapCell & { st?: unknown }) | undefined, l = cellAt(ctx.live, id) as (SnapCell & { st?: unknown }) | undefined
        if (r && (r.f !== (l?.f) || JSON.stringify(r.st) !== JSON.stringify(l?.st))) return false
      }
      return cellTrusted(ctx, id)
    }
    // A v1-only spill cell of a v1 anchor inside a pasted array's box (empty in live).
    const sp = (cellAt(ctx.ref, id) as SnapCell | undefined)?.sp
    if (part || !sp || cellAt(ctx.live, id)) return false
    return !!pastedCseArray(ctx, `${m[1]}!${a1(sp.row, sp.col)}`)
  }
})

// ---------------------------------------------------------------------------------------------
// 11e. v1's rebuild reads CSE members before the array (approved 2026-11-12, after a resync only)
// ---------------------------------------------------------------------------------------------

/** Is `id` a member of a multi-cell CSE array in `snap` other than its top-left anchor? */
function nonAnchorMember(snap: Snapshot, id: string): boolean {
  const c = cellAt(snap, id) as (SnapCell & { ar?: ArrayBox }) | undefined
  if (!c?.ar) return false
  const [row, col] = parseA1(id.slice(id.indexOf('!') + 1))
  return row !== Math.min(c.ar.start.row, c.ar.end.row) || col !== Math.min(c.ar.start.col, c.ar.end.col)
}

KNOWN_REFERENCE_BUGS.push({
  id: 'v1-rebuild-reads-cse-member-before-array',
  explanation:
    "v1's engine rebuild (which every resync uses) can evaluate a formula reading a non-anchor member of a legacy " +
    '(CSE) array before the array itself and never re-runs it, so the reader keeps the blank value. Excel and live ' +
    'order the reader after the array. E.g. {=C1:C2*2} in C19:C20, D1 =C1*2 filled down to D63, delete rows 1:3: the ' +
    'array becomes {=#REF!*2} in C16:C17 and live shows D17 =C17*2 as #REF!; v1, rebuilt from that state, shows 0. ' +
    'Seeds (only right after a resync): formulas (same text in both cores) with a static reference to a cell that is a ' +
    "non-anchor member of a multi-cell CSE array in live. Explains value / spill differences of seeds and their " +
    '(transitive) dependents where live holds the corrected result.',
  afterResyncOnly: true,
  repro: [
    { k: 'cse', s: 0, a: [18, 2, 19, 2], f: 'C1:C2*2' },
    { k: 'set', s: 0, r: 0, c: 3, v: '=C1*2' },
    { k: 'fill', s: 0, a: [0, 3, 62, 3], dir: 'down' },
    { k: 'del', s: 0, axis: 'row', at: 0, n: 3 }
  ],
  explains(ctx, d) {
    if (!ctx.afterResync) return false
    const cell = cellOf(d, ctx)
    if (!cell) return false
    const m = model(ctx)
    let affected = m.affected.get(this.id)
    if (!affected) {
      const seeds = new Set<string>()
      for (const f of m.formulas) {
        const l = cellAt(ctx.live, f.id), r = cellAt(ctx.ref, f.id)
        if (!l || !r || l.f !== r.f || l.f === undefined) continue
        const reads = staticRects(f.rects).some((rc) => {
          if ((rc.r2 - rc.r1 + 1) * (rc.c2 - rc.c1 + 1) > MAX_READER_CELLS) return false
          for (let rr = rc.r1; rr <= rc.r2; rr++) for (let cc = rc.c1; cc <= rc.c2; cc++) if (nonAnchorMember(ctx.live, `${rc.sheet}!${a1(rr, cc)}`)) return true
          return false
        })
        if (reads) seeds.add(f.id)
      }
      m.affected.set(this.id, (affected = closure(ctx, seeds)))
    }
    return affected.has(cell) && cellTrusted(ctx, cell)
  }
})

// ---------------------------------------------------------------------------------------------
// 12. Stale reader of a spill cell that moved away in an insert / delete
// ---------------------------------------------------------------------------------------------

/** Readers are only checked cell by cell over small static ranges. */
const MAX_READER_CELLS = 400

KNOWN_REFERENCE_BUGS.push({
  id: 'v1-stale-reader-of-moved-spill',
  explanation:
    'When a step moves or removes cells of a spill (an insert / delete shifting them, or an edit inside the spill area ' +
    'blocking it, or a recalculation rewriting a spilled value), v1 drops / rewrites those spill cells and re-spills the anchor without ' +
    'dirtying the formulas that read the old spill cells, so they keep the old spilled value. E.g. a TRANSPOSE spilling ' +
    "into C4:F5 and G3 =(F5) reading a spilled 'b'; insert 3 cols at D: the reader becomes J3 =(I5), v1 keeps 'b', Excel " +
    'and live give 0 (I5 is empty after the re-spill). Seeds (any step): formulas (same text in both ' +
    'cores) referencing a cell whose pre-step image was a spill child of an anchor that still exists after the step but ' +
    "no longer spills into that cell, and whose formula re-evaluated by v1's OWN engine on v1's settled state gives " +
    "live's result. Explains value / spill differences of seeds, their spill cells and (transitive) dependents.",
  repro: [
    { k: 'set', s: 0, r: 3, c: 1, v: 'b' },
    { k: 'set', s: 0, r: 3, c: 2, v: '=TRANSPOSE(A1:B4)' },
    { k: 'set', s: 0, r: 2, c: 6, v: '=(F5)' },
    { k: 'ins', s: 0, axis: 'col', at: 3, n: 3 }
  ],
  explains(ctx, d) {
    const cell = cellOf(d, ctx)
    const op = ctx.op
    if (!cell || !ctx.refBefore) return false
    const before = ctx.refBefore
    const m = model(ctx)
    let affected = m.affected.get(this.id)
    if (!affected) {
      const seeds = new Set<string>()
      const n = ctx.ref.sheets.length
      const readsMovedSpill = (r: Rect) => {
        if ((r.r2 - r.r1 + 1) * (r.c2 - r.c1 + 1) > MAX_READER_CELLS) return false
        for (let row = r.r1; row <= r.r2; row++)
          for (let col = r.c1; col <= r.c2; col++) {
            const was = beforePos(op, n, r.sheet, row, col)
            const prior = was ? (before.sheets[r.sheet]?.cells[a1(was[0], was[1])] as SnapCell | undefined) : undefined
            const sp = prior?.sp
            if (!sp) continue
            const anchor = afterPos(op, n, r.sheet, sp.row, sp.col)
            const now = (ctx.ref.sheets[r.sheet]?.cells[a1(row, col)] as SnapCell | undefined)?.sp
            // The anchor was deleted by this step: the cell no longer belongs to any spill.
            if (!anchor) {
              if (op.k === 'del' && !now) return true
              continue
            }
            if (cellAt(ctx.ref, `${r.sheet}!${a1(anchor[0], anchor[1])}`)?.f === undefined) continue
            if (!now || now.row !== anchor[0] || now.col !== anchor[1]) return true
            // Still spilled by the same anchor, but its value changed (the re-spill rewrote it).
            if (!sameScalar(anchorScalar(prior!.v ?? null), anchorScalar(cellAt(ctx.ref, `${r.sheet}!${a1(row, col)}`)?.v ?? null))) return true
          }
        return false
      }
      for (const f of m.formulas) if (staticRects(f.rects).some(readsMovedSpill) && reevaluatesToLive(ctx, f)) seeds.add(f.id)
      m.affected.set(this.id, (affected = closure(ctx, seeds)))
    }
    return affected.has(cell) && cellTrusted(ctx, cell)
  }
})

// ---------------------------------------------------------------------------------------------
// 13. Spill conflicts resolved differently by a fresh rebuild (right after a resync only)
// ---------------------------------------------------------------------------------------------

// (Entry "v1-rebuild-spill-conflict-order" retired 2026-11-11: after a resync, a spill conflict v1's
// fresh rebuild resolves differently is now explained by the entry whose seed it is, because live's
// placement is checked against v1's corrected result (cellTrusted / placesLikeLive); its repro
// passes without it.)

// ---------------------------------------------------------------------------------------------
// 14. Missed cycle through an actual spill (v1 never sees the spill edge)
// ---------------------------------------------------------------------------------------------

KNOWN_REFERENCE_BUGS.push({
  id: 'v1-missed-cycle-through-actual-spill',
  explanation:
    'A cycle that runs through the cells an array formula actually spills into: e.g. C7=19, E4:E7 =SUM($C$1:C4) ' +
    'filled down, B5 =UNIQUE(E$7:$F$9) — UNIQUE gives 2 rows (Excel treats all-blank rows as equal), B5 spills into ' +
    'C5:C6, E7 reads C5:C6 and B5 reads E7: a real circular reference, 0 in Excel and live. v1 clips the result and ' +
    "never sees the spill edge (B5 = E7 = 19). Seeds: formulas (same text in both cores) that LIVE flags circular and " +
    "v1 does not, on a cycle among live-circular formulas that uses at least one edge into an anchor's GUARANTEED " +
    'result box (exact for TRANSPOSE / SORT / SORTBY over an explicit range; one row of the source width for UNIQUE; ' +
    'never FILTER, which may return no rows) beyond the anchor cell. Explains value / spill differences of seeds, ' +
    'their spill cells and (transitive) dependents.',
  repro: [
    { k: 'set', s: 0, r: 6, c: 2, v: '19' },
    { k: 'set', s: 0, r: 3, c: 4, v: '=SUM($C$1:C4)' },
    { k: 'fill', s: 0, a: [3, 4, 6, 4], dir: 'down' },
    { k: 'set', s: 0, r: 4, c: 1, v: '=UNIQUE(E$7:$F$9)' }
  ],
  explains(ctx, d) {
    const cell = cellOf(d, ctx)
    const liveCirc = ctx.liveCircular
    if (!cell || !liveCirc?.size) return false
    const m = model(ctx)
    let affected = m.affected.get(this.id)
    if (!affected) {
      const refCirc = circularCells(ctx.refWb)
      const cand = m.formulas.filter((f) => liveCirc.has(f.id) && cellAt(ctx.ref, f.id)?.f === f.text && cellAt(ctx.live, f.id)?.f === f.text)
      const own = (f: FormulaInfo): Rect => {
        const [r, c] = parseA1(f.id.slice(f.id.indexOf('!') + 1))
        return { sheet: f.sheet, r1: r, c1: c, r2: r, c2: c, kind: 'area' }
      }
      // The result box: the guaranteed one for a top-level array function (never FILTER, which may
      // return no rows), and the box of the formula's corrected result (v1 re-evaluating it with its
      // known bugs neutralised), e.g. =3.22/SORT(7:8).
      const boxes = new Map<string, Rect[]>()
      const box = (f: FormulaInfo): Rect[] => {
        let b = boxes.get(f.id)
        if (!b) boxes.set(f.id, (b = [/^FILTER\(/i.test(f.text) ? own(f) : minimalResultBox(ctx, f), correctedBox(ctx, f)]))
        return b
      }
      const reads = (a: FormulaInfo, area: Rect) => a.rects.some((r) => r.kind !== 'dynamic' && intersects(r, area))
      const next = new Map(cand.map((a) => [a.id, cand.filter((b) => b.id !== a.id && (reads(a, own(b)) || box(b).some((x) => reads(a, x))))]))
      const reaches = (from: string, to: string) => {
        const seen = new Set<string>()
        const stack = [from]
        while (stack.length) {
          const id = stack.pop()!
          if (id === to) return true
          if (seen.has(id)) continue
          seen.add(id)
          stack.push(...(next.get(id) ?? []).map((f) => f.id))
        }
        return false
      }
      const seeds = new Set<string>()
      for (const a of cand)
        for (const b of next.get(a.id)!) {
          // An edge only through b's spill box (not its cell), closing a cycle v1 does not flag.
          if (reads(a, own(b)) || refCirc.has(a.id) || refCirc.has(b.id) || !reaches(b.id, a.id)) continue
          seeds.add(a.id)
          seeds.add(b.id)
        }
      m.affected.set('seeds:' + this.id, seeds)
      m.affected.set(this.id, (affected = closure(ctx, seeds)))
    }
    return affected.has(cell) && cellTrusted(ctx, cell, true)
  }
})
CIRCULAR_SEEDERS.push(seederOf(KNOWN_REFERENCE_BUGS[KNOWN_REFERENCE_BUGS.length - 1]))

// =============================================================================================
// KNOWN LIVE LIMITATIONS — where the LIVE core is documented as not matching Excel
// (docs/PERFORMANCE_PLAN.md, "Engine semantics", Known limitation). Separate from the v1-bug classes,
// checked before them (no v1 class may absorb these), values / spills of the members only, with
// their own share guard. Every entry is lead-approved.
// =============================================================================================

export const KNOWN_LIVE_LIMITATIONS: KnownReferenceBug[] = []

/**
 * Formulas (same text in both cores) on a cycle that uses BOTH an edge through a computed
 * reference (a resolved OFFSET / INDIRECT target) and an edge into a spill (a cell of another
 * formula's spill area in either core, not its anchor). Edges: a -> b when one of a's references
 * covers b's cell or b's spill area. Strongly connected components; a component (or a self-loop)
 * qualifies when its internal edges include both kinds.
 */
function dynamicSpillCycleMembers(ctx: KnownBugContext): Set<string> {
  const m = model(ctx)
  const key = 'seeds:live-cycle'
  const cached = m.affected.get(key)
  if (cached) return cached
  const out = new Set<string>()
  m.affected.set(key, out)
  const same = m.formulas.filter((f) => cellAt(ctx.ref, f.id)?.f === f.text && cellAt(ctx.live, f.id)?.f === f.text)
  if (!same.length) return out
  const byId = new Map(same.map((f) => [f.id, f]))
  // cell -> [owner formula, isSpillCell]
  const owner = new Map<string, [string, boolean][]>()
  const own = (cell: string, f: string, spill: boolean) => {
    const l = owner.get(cell) ?? []
    if (!l.some(([x, s]) => x === f && s === spill)) l.push([f, spill])
    owner.set(cell, l)
  }
  for (const f of same) own(f.id, f.id, false)
  for (const [anchor, cells] of refIndex(ctx).spills) if (byId.has(anchor)) for (const c of cells) own(c, anchor, true)
  // owner cells per sheet and column, sorted by row, parsed once: a rect visits only the owner
  // cells inside it (not every cell of the rect: n²/2 cells for n running totals)
  const ownerCols = new Map<number, Map<number, { row: number; cell: string }[]>>()
  for (const cell of owner.keys()) {
    const bang = cell.indexOf('!')
    const sh = Number(cell.slice(0, bang))
    const [row, col] = parseA1(cell.slice(bang + 1))
    let bySheet = ownerCols.get(sh)
    if (!bySheet) ownerCols.set(sh, (bySheet = new Map()))
    const list = bySheet.get(col)
    if (list) list.push({ row, cell })
    else bySheet.set(col, [{ row, cell }])
  }
  for (const bySheet of ownerCols.values()) for (const list of bySheet.values()) list.sort((x, y) => x.row - y.row)
  const ownersIn = (r: Rect, visit: (cell: string) => void) => {
    const bySheet = ownerCols.get(r.sheet)
    if (!bySheet) return
    const inCol = (list: { row: number; cell: string }[]) => {
      let lo = 0, hi = list.length
      while (lo < hi) {
        const mid = (lo + hi) >> 1
        if (list[mid].row < r.r1) lo = mid + 1
        else hi = mid
      }
      for (let i = lo; i < list.length && list[i].row <= r.r2; i++) visit(list[i].cell)
    }
    if (r.c2 - r.c1 + 1 <= bySheet.size) {
      for (let col = r.c1; col <= r.c2; col++) {
        const list = bySheet.get(col)
        if (list) inCol(list)
      }
    } else for (const [col, list] of bySheet) if (col >= r.c1 && col <= r.c2) inCol(list)
  }
  // edges a -> b with kinds
  const edges = new Map<string, Map<string, { dyn: boolean; spill: boolean }>>()
  for (const a of same) {
    const out2 = new Map<string, { dyn: boolean; spill: boolean }>()
    for (const r of a.rects) {
      const visit = (cell: string) => {
        for (const [b, spill] of owner.get(cell) ?? []) {
          const e = out2.get(b) ?? { dyn: false, spill: false }
          if (r.kind === 'dynamic') e.dyn = true
          if (spill) e.spill = true
          out2.set(b, e)
        }
      }
      // (the rect's cells that own something, as before; the edges are a set, order is irrelevant)
      ownersIn(r, visit)
    }
    edges.set(a.id, out2)
  }
  // Tarjan's strongly connected components (iterative).
  let index = 0
  const idx = new Map<string, number>(), low = new Map<string, number>(), onStack = new Set<string>(), stack: string[] = []
  for (const start of same.map((f) => f.id)) {
    if (idx.has(start)) continue
    const work: [string, string[]][] = [[start, [...(edges.get(start)?.keys() ?? [])]]]
    idx.set(start, index), low.set(start, index++), stack.push(start), onStack.add(start)
    while (work.length) {
      const [v, next] = work[work.length - 1]
      if (next.length) {
        const w = next.pop()!
        if (!idx.has(w)) {
          idx.set(w, index), low.set(w, index++), stack.push(w), onStack.add(w)
          work.push([w, [...(edges.get(w)?.keys() ?? [])]])
        } else if (onStack.has(w)) low.set(v, Math.min(low.get(v)!, idx.get(w)!))
        continue
      }
      work.pop()
      if (work.length) {
        const u = work[work.length - 1][0]
        low.set(u, Math.min(low.get(u)!, low.get(v)!))
      }
      if (low.get(v) !== idx.get(v)) continue
      const comp: string[] = []
      for (let w = stack.pop()!; ; w = stack.pop()!) {
        onStack.delete(w)
        comp.push(w)
        if (w === v) break
      }
      const set = new Set(comp)
      let dyn = false, spill = false, cyclic = comp.length > 1
      for (const a of comp)
        for (const [b, e] of edges.get(a) ?? []) {
          if (!set.has(b)) continue
          if (a === b) cyclic = true
          dyn ||= e.dyn
          spill ||= e.spill
        }
      if (cyclic && dyn && spill) for (const c of comp) out.add(c)
    }
  }
  return out
}

KNOWN_LIVE_LIMITATIONS.push({
  id: 'live-cycle-through-dynamic-ref-and-spill',
  explanation:
    'Known live limitation (plan, "Engine semantics"): a cycle that runs through both a dynamic reference ' +
    "(OFFSET / INDIRECT) and a spill is invisible to the static graph, so its members' values can depend on history " +
    '(incremental vs rebuild), where Excel reports a circular reference. E.g. B1 =AND(SUM(OFFSET(G$5,0,0,3,3)),…) ' +
    'reads the spill of E6 =UNIQUE(1:1), which reads row 1. Explains ONLY value / spill differences of cells whose ' +
    'producing formulas (same text in both cores) are all members of such a cycle — never their dependents.',
  repro: [
    { k: 'set', s: 0, r: 0, c: 1, v: '=AND(SUM(OFFSET(G$5,0,0,3,3)),ROW($C9))' },
    { k: 'set', s: 0, r: 5, c: 4, v: '=UNIQUE(1:1)' },
    { k: 'set', s: 0, r: 0, c: 6, v: '=COUNTIFS(C12:C15,">3",B7:B12,"a")' },
    { k: 'move', s: 0, a: [0, 1, 2, 2], ts: -1, r: 9, c: 4 },
    { k: 'undo' }
  ],
  explains(ctx, d) {
    const cell = cellOf(d, ctx)
    if (!cell) return false
    const members = dynamicSpillCycleMembers(ctx)
    if (!members.size) return false
    const ps = producers(ctx, cell)
    return ps.length > 0 && ps.every((p) => members.has(p))
  }
})
