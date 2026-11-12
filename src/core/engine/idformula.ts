/**
 * Id-anchored formulas (Wave B): a formula's text split into literal pieces and references whose
 * row / column endpoints are permanent line ids (model/order.ts), not positions.
 *
 * Inserting or deleting rows/columns then needs no text rewrite: references follow their lines by
 * construction, and A1 text is regenerated on demand from the current positions (`render`). Only
 * the endpoints that LEFT the sheet need an explicit patch (`applyBand`), matching the semantics of
 * adjustFormulaText (Excel):
 *  - a single reference to a deleted line is #REF! (it comes back on undo with its line);
 *  - a single reference / range start pushed off the end by an insert is #REF! for good;
 *  - a range end pushed off by an insert clamps to the last line (A2:A1048576 stays);
 *  - a deleted range endpoint snaps inward to the nearest surviving line; a fully deleted range
 *    is #REF!.
 * Patches are returned so the caller can revert them on undo (and recompute them on redo).
 *
 * Whole-column / whole-row references keep their unbounded dimension as fixed numbers. 3D
 * references (Sheet1:Sheet3!A1) are not supported (anchor returns null: keep the text).
 */
import { MAX_COLS, MAX_ROWS, quoteSheetName } from '../model/address'
import type { Workbook } from '../model/workbook'
import type { Sheet } from '../model/sheet'
import { formatRefInfo, tokenize, type RefInfo } from './tokenizer'

export interface IdRef {
  /** Sheet the reference points at. */
  sheetId: string
  /** Sheet name as written (undefined: unqualified, the formula's own sheet). */
  sheetText: string | undefined
  kind: 'cell' | 'range' | 'cols' | 'rows'
  /** Row ids (fixed logical rows for 'cols'). */
  r1: number
  r2: number
  /** Column ids (fixed logical columns for 'rows'). */
  c1: number
  c2: number
  ar1: boolean
  ac1: boolean
  ar2: boolean
  ac2: boolean
  trim?: RefInfo['trim']
  /** Permanently #REF! (destroyed by a structural change). */
  dead: boolean
  /** Original text and the logical positions it was written at (kept verbatim while they hold). */
  orig: string
  o1: number
  o2: number
  o3: number
  o4: number
}

export interface IdFormula {
  /** Literal text around the references: pieces.length === refs.length + 1. */
  pieces: string[]
  refs: IdRef[]
}

/** One reversible endpoint change made by applyBand. */
export interface Patch {
  ref: IdRef
  field: 'r1' | 'r2' | 'c1' | 'c2' | 'dead'
  old: number | boolean
}

export interface Band {
  sheetId: string
  rows: boolean
  insert: boolean
  at: number
  count: number
}

const rowIds = (s: Sheet) => s.rows
const colIds = (s: Sheet) => s.cols

/**
 * Split a formula (no leading "=") living on `hostSheetId` into pieces and id-anchored references.
 * Null when it holds a reference form this representation does not cover (3D references).
 */
export function anchorFormula(formula: string, hostSheetId: string, wb: Workbook): IdFormula | null {
  const host = wb.getSheet(hostSheetId)
  if (!host) return null
  const pieces: string[] = []
  const refs: IdRef[] = []
  let last = 0
  for (const t of tokenize(formula)) {
    if (t.type !== 'ref' || !t.ref) continue
    const info = t.ref
    if (info.kind === 'error') continue
    if (info.sheet2 !== undefined) return null
    const sheet = info.sheet === undefined ? host : wb.getSheetByName(info.sheet)
    if (!sheet) continue // a reference to a missing sheet stays literal text (#REF! when evaluated)
    const rows = rowIds(sheet)
    const cols = colIds(sheet)
    const idR = info.kind !== 'cols'
    const idC = info.kind !== 'rows'
    pieces.push(formula.slice(last, t.start))
    last = t.end
    const kind = info.kind
    refs.push({
      sheetId: sheet.id,
      sheetText: info.sheet,
      kind,
      r1: idR ? rows.id(info.r1) : info.r1,
      r2: idR ? rows.id(info.r2) : info.r2,
      c1: idC ? cols.id(info.c1) : info.c1,
      c2: idC ? cols.id(info.c2) : info.c2,
      ar1: info.ar1,
      ac1: info.ac1,
      ar2: info.ar2,
      ac2: info.ac2,
      trim: info.trim,
      dead: false,
      orig: formula.slice(t.start, t.end),
      o1: info.r1,
      o2: info.r2,
      o3: info.c1,
      o4: info.c2
    })
  }
  pieces.push(formula.slice(last))
  return { pieces, refs }
}

/** Current logical extent of a reference, or null when it is #REF!. */
export function resolveRef(ref: IdRef, wb: Workbook): { r1: number; r2: number; c1: number; c2: number } | null {
  if (ref.dead) return null
  const sheet = wb.getSheet(ref.sheetId)
  if (!sheet) return null
  const idR = ref.kind !== 'cols'
  const idC = ref.kind !== 'rows'
  const r1 = idR ? sheet.rows.pos(ref.r1) : ref.r1
  const r2 = idR ? sheet.rows.pos(ref.r2) : ref.r2
  const c1 = idC ? sheet.cols.pos(ref.c1) : ref.c1
  const c2 = idC ? sheet.cols.pos(ref.c2) : ref.c2
  if (r1 < 0 || r2 < 0 || c1 < 0 || c2 < 0) return null
  return { r1, r2, c1, c2 }
}

/** A1 text of one reference at the current positions. */
export function renderRef(ref: IdRef, wb: Workbook): string {
  const at = resolveRef(ref, wb)
  const info: RefInfo = {
    sheet: ref.sheetText,
    kind: at ? ref.kind : 'error',
    r1: at ? at.r1 : 0,
    r2: at ? at.r2 : 0,
    c1: at ? at.c1 : 0,
    c2: at ? at.c2 : 0,
    ar1: ref.ar1,
    ac1: ref.ac1,
    ar2: ref.ar2,
    ac2: ref.ac2,
    trim: ref.trim
  }
  if (at && at.r1 === ref.o1 && at.r2 === ref.o2 && at.c1 === ref.o3 && at.c2 === ref.o4) return ref.orig
  return formatRefInfo(info, quoteSheetName)
}

/** Formula text at the current positions. */
export function renderFormula(f: IdFormula, wb: Workbook): string {
  if (!f.refs.length) return f.pieces[0]
  let out = f.pieces[0]
  for (let i = 0; i < f.refs.length; i++) out += renderRef(f.refs[i], wb) + f.pieces[i + 1]
  return out
}

/**
 * Patch the endpoints a band change (already applied to the sheet's order) moved off the sheet.
 * Returns the patches made (empty when nothing changed), to revert on undo.
 */
export function applyBand(f: IdFormula, wb: Workbook, band: Band): Patch[] {
  const out: Patch[] = []
  const sheet = wb.getSheet(band.sheetId)
  if (!sheet) return out
  const order = band.rows ? sheet.rows : sheet.cols
  const last = (band.rows ? MAX_ROWS : MAX_COLS) - 1
  for (const ref of f.refs) {
    if (ref.dead || ref.sheetId !== band.sheetId) continue
    if (band.rows ? ref.kind === 'cols' : ref.kind === 'rows') continue
    const k1 = band.rows ? 'r1' : 'c1'
    const k2 = band.rows ? 'r2' : 'c2'
    const gone1 = order.pos(ref[k1]) < 0
    const gone2 = order.pos(ref[k2]) < 0
    if (!gone1 && !gone2) continue
    const set = (field: 'r1' | 'r2' | 'c1' | 'c2', id: number) => {
      out.push({ ref, field, old: ref[field] })
      ref[field] = id
    }
    const kill = () => {
      out.push({ ref, field: 'dead', old: false })
      ref.dead = true
    }
    if (ref.kind === 'cell') {
      // a deleted cell is #REF! through its missing line (and returns with it on undo);
      // one pushed off the end by an insert is #REF! for good
      if (band.insert) kill()
      continue
    }
    if (band.insert) {
      if (gone1) kill()
      else set(k2, order.id(last))
      continue
    }
    // delete: snap inward; [at, at+count) is gone, so the line now at `at` follows the block
    if (gone1 && gone2) kill()
    else if (gone1) set(k1, order.id(band.at))
    else set(k2, order.id(band.at - 1))
  }
  return out
}

/** Revert patches made by applyBand (in reverse order). */
export function revertPatches(patches: Patch[]): void {
  for (let i = patches.length - 1; i >= 0; i--) {
    const p = patches[i]
    if (p.field === 'dead') p.ref.dead = p.old as boolean
    else p.ref[p.field] = p.old as number
  }
}
