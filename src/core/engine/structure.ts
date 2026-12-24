/**
 * Structural states and formula text across them (Wave B).
 *
 * The engine owns formula text (Workbook.setFormulaProvider). Its revision ("token") is the sum
 * of every row / column order revision of every sheet it has seen: monotonic, and bumped exactly
 * once by each band edit (insert / delete rows or columns, forward or undone). A cell's stamp is
 * the token its text was valid at. The engine logs the band step behind each token, so any text
 * can be carried from the state it was written at to the current one with the same text rewrite
 * the old engine did eagerly (adjustFormulaText), step by step. Formulas whose references a step
 * destroys (deleted lines, lines pushed off the end) are rewritten explicitly when the step is
 * applied; their texts before / after are recorded so undo restores them exactly.
 */
import { MAX_COLS, MAX_ROWS } from '../model/address'
import type { Sheet } from '../model/sheet'
import type { StructuralChange } from '../model/types'
import type { Workbook } from '../model/workbook'
import { adjustFormulaSteps, adjustFormulaText } from './adjust'

export type BandChange = Extract<StructuralChange, { kind: 'insertRows' | 'deleteRows' | 'insertCols' | 'deleteCols' }>

export const PHYS_COLS = 2 ** 22
export const physKey = (rid: number, cid: number): number => rid * PHYS_COLS + cid
export const physRow = (pk: number): number => Math.floor(pk / PHYS_COLS)
export const physCol = (pk: number): number => pk - Math.floor(pk / PHYS_COLS) * PHYS_COLS

export function isBand(c: StructuralChange): c is BandChange {
  return c.kind === 'insertRows' || c.kind === 'deleteRows' || c.kind === 'insertCols' || c.kind === 'deleteCols'
}

/** One applied band edit, in the direction it was applied. */
export interface BandStep {
  change: BandChange
  /** 1: as recorded (forward / redo), -1: undone. */
  dir: 1 | -1
  tok: number
  sheetId: string
  rows: boolean
  /** The effective edit: lines inserted (`insert`) or removed at `at`. */
  insert: boolean
  at: number
  count: number
  /** Ids inserted (effective insert) or removed (effective delete) at `at`. */
  ids: Int32Array
  /** Effective insert: ids pushed off the end. Effective delete: ids put back at the end. */
  end: Int32Array
  /** recordKey(host sheet, host physKey) -> [text before, text after] of formulas the forward step rewrote (shared by every application of the change). */
  records: Map<string, [string, string]> | null
}

export const recordKey = (sheetId: string, pk: number): string => sheetId + ':' + pk

export function inverseChange(c: BandChange): BandChange {
  switch (c.kind) {
    case 'insertRows':
      return { kind: 'deleteRows', sheetId: c.sheetId, at: c.at, count: c.count }
    case 'deleteRows':
      return { kind: 'insertRows', sheetId: c.sheetId, at: c.at, count: c.count }
    case 'insertCols':
      return { kind: 'deleteCols', sheetId: c.sheetId, at: c.at, count: c.count }
    default:
      return { kind: 'insertCols', sheetId: c.sheetId, at: c.at, count: c.count }
  }
}

const EMPTY = new Int32Array(0)

export function makeStep(change: BandChange, dir: 1 | -1, tok: number): BandStep {
  const rows = change.kind === 'insertRows' || change.kind === 'deleteRows'
  const fwdInsert = change.kind === 'insertRows' || change.kind === 'insertCols'
  const insert = fwdInsert === (dir === 1)
  const ids = change.ids ?? EMPTY
  const dropped = (change as { dropped?: Int32Array }).dropped ?? EMPTY
  return {
    change,
    dir,
    tok,
    sheetId: change.sheetId,
    rows,
    insert,
    at: change.at,
    count: change.count,
    ids,
    // forward insert pushes `dropped` off; its undo puts them back. Deletes refill the end with
    // fresh ids nobody references (not tracked).
    end: fwdInsert ? dropped : EMPTY,
    records: null
  }
}

/** Log of applied steps by token, with text translation between tokens. */
export class StepLog {
  private toks: number[] = []
  private steps: BandStep[] = []
  constructor(private readonly wb: Workbook) {}

  get size(): number {
    return this.steps.length
  }

  add(step: BandStep): void {
    // tokens arrive in increasing order (a rebuild never rewinds them)
    const n = this.toks.length
    if (n && step.tok <= this.toks[n - 1]) {
      // re-logged (should not happen): keep the order valid
      let i = n
      while (i > 0 && this.toks[i - 1] >= step.tok) i--
      this.toks.splice(i, this.toks.length - i)
      this.steps.splice(i, this.steps.length - i)
    }
    this.toks.push(step.tok)
    this.steps.push(step)
  }

  /** Index of the first step with tok > t. */
  private after(t: number): number {
    let lo = 0
    let hi = this.toks.length
    while (lo < hi) {
      const m = (lo + hi) >> 1
      if (this.toks[m] <= t) lo = m + 1
      else hi = m
    }
    return lo
  }

  /** Steps with from < tok <= to, in order. */
  between(from: number, to: number): BandStep[] {
    const out: BandStep[] = []
    for (let i = this.after(from); i < this.toks.length && this.toks[i] <= to; i++) out.push(this.steps[i])
    return out
  }

  /** Carry formula text (no "="; living in host cell `pk` of sheet `hostId`) from token `from` to `to`. */
  translate(text: string, hostId: string, pk: number, from: number, to: number): string {
    if (from >= to) return text
    // A step and its own undo (or an undo and its redo) cancel out: the text is what it was. Going
    // through both would lose a reference to deleted lines for good when nobody recorded this cell,
    // e.g. on a sheet that was away meanwhile (its deletion undone after theirs).
    const steps: BandStep[] = []
    for (let i = this.after(from); i < this.toks.length && this.toks[i] <= to; i++) {
      const s = this.steps[i]
      const last = steps[steps.length - 1]
      if (last !== undefined && last.change === s.change && last.dir !== s.dir) steps.pop()
      else steps.push(s)
    }
    if (steps.length > 1) {
      // one tokenization for the whole run, unless a step rewrote this very cell
      const rk = recordKey(hostId, pk)
      if (!steps.some((s) => s.records?.has(rk))) {
        const changes: StructuralChange[] = steps.map((s) => (s.dir === 1 ? s.change : inverseChange(s.change)))
        return adjustFormulaSteps(text, hostId, changes, this.wb)
      }
    }
    for (const s of steps) text = stepText(s, text, hostId, pk, this.wb)
    return text
  }
}

/** A formula's text after one step. */
export function stepText(step: BandStep, text: string, hostId: string, pk: number, wb: Workbook): string {
  const rec = step.records?.get(recordKey(hostId, pk))
  if (step.dir === 1) {
    if (rec && text === rec[0]) return rec[1]
    return adjustFormulaText(text, hostId, step.change, wb)
  }
  if (rec && text === rec[1]) return rec[0]
  return adjustFormulaText(text, hostId, inverseChange(step.change), wb)
}

const indexIn = (ids: Int32Array, id: number): number => {
  for (let i = 0; i < ids.length; i++) if (ids[i] === id) return i
  return -1
}

/**
 * Position of line `id` BEFORE `step`, given its position after it (-1 when it was not on the
 * sheet then). Only for the step's own sheet and axis.
 */
export function posBefore(step: BandStep, id: number, after: number): number {
  const n = step.rows ? MAX_ROWS : MAX_COLS
  const k = step.count
  if (step.insert) {
    if (indexIn(step.ids, id) >= 0) return -1
    const e = indexIn(step.end, id)
    if (e >= 0) return n - step.end.length + e
    if (after < 0) return -1
    return after >= step.at + k ? after - k : after
  }
  const i = indexIn(step.ids, id)
  if (i >= 0) return step.at + i
  if (indexIn(step.end, id) >= 0) return -1
  if (after < 0) return -1
  return after >= step.at ? after + k : after
}

/** Sum of the order revisions of `sheets` (the provider token). */
export function orderToken(sheets: Iterable<Sheet>): number {
  let t = 0
  for (const s of sheets) t += s.rows.revision + s.cols.revision
  return t
}
