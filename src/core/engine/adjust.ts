/**
 * Formula text rewriting for structural changes and copy/fill.
 *
 * Works on the token stream so everything except the affected references is
 * preserved byte-for-byte (spacing, function-name case, etc.).
 */
import { MAX_COLS, MAX_ROWS, quoteSheetName, type CellAddress } from '../model/address'
import type { StructuralChange } from '../model/types'
import type { Workbook } from '../model/workbook'
import { formatRefInfo, tokenize, type RefInfo, type Token } from './tokenizer'
import { isVerifiedShape, scanShape, type Shape } from './shape'

const REF_ERR = '#REF!'

function prefixOf(info: RefInfo): string {
  if (info.sheet === undefined) return ''
  return formatRefInfo({ ...info, kind: 'error' }, quoteSheetName).slice(0, -REF_ERR.length)
}

function render(info: RefInfo): string {
  return formatRefInfo(info, quoteSheetName)
}

/** Adjust [s, e] for inserting/deleting `count` lines at `at`. Returns null when fully deleted / pushed off. */
function adjustSpan(s: number, e: number, at: number, count: number, insert: boolean, max: number, isRange: boolean): [number, number] | null {
  if (insert) {
    if (s >= at) s += count
    if (e >= at) e += count
    if (s > max) return null
    if (e > max) {
      if (!isRange) return null
      e = max
    }
    return [s, e]
  }
  const delEnd = at + count - 1
  if (!isRange) {
    if (s >= at && s <= delEnd) return null
    if (s > delEnd) s -= count
    return [s, s]
  }
  if (s > delEnd) s -= count
  else if (s >= at) s = at
  if (e > delEnd) e -= count
  else if (e >= at) e = at - 1
  if (e < s) return null
  return [s, e]
}

function bandChange(info: RefInfo, change: Extract<StructuralChange, { kind: 'insertRows' | 'deleteRows' | 'insertCols' | 'deleteCols' }>): RefInfo | null {
  const rows = change.kind === 'insertRows' || change.kind === 'deleteRows'
  const insert = change.kind === 'insertRows' || change.kind === 'insertCols'
  if (rows && info.kind === 'cols') return info
  if (!rows && info.kind === 'rows') return info
  const isRange = info.kind !== 'cell'
  if (rows) {
    const r = adjustSpan(info.r1, info.r2, change.at, change.count, insert, MAX_ROWS - 1, isRange)
    if (!r) return null
    return { ...info, r1: r[0], r2: r[1] }
  }
  const c = adjustSpan(info.c1, info.c2, change.at, change.count, insert, MAX_COLS - 1, isRange)
  if (!c) return null
  return { ...info, c1: c[0], c2: c[1] }
}

/**
 * Rewrite the references in `formula` (which lives on sheet `formulaSheetId`)
 * for a structural change. Deleted references become #REF!.
 */
export function adjustFormulaText(formula: string, formulaSheetId: string, change: StructuralChange, wb: Workbook): string {
  // Fast path: a verified shape has only plain references on the formula's own sheet, so only
  // those can change and nothing needs re-tokenizing (insert rows on a 4M-cell sheet).
  const shape = scanShape(formula)
  if (shape && isVerifiedShape(shape)) return adjustShaped(formula, shape, formulaSheetId, change, wb)
  return adjustFormulaTokens(formula, formulaSheetId, change, wb)
}

/** adjustFormulaText via the full tokenizer (exported for tests of the fast path). */
export function adjustFormulaTokens(formula: string, formulaSheetId: string, change: StructuralChange, wb: Workbook): string {
  const tokens = tokenize(formula)
  let changed = false
  const parts: string[] = []
  const sheetIdOf = (info: { sheet?: string }): string | undefined =>
    info.sheet === undefined ? formulaSheetId : wb.getSheetByName(info.sheet)?.id

  for (const t of tokens) {
    let text = t.text
    if (t.type === 'ref' && t.ref && t.ref.kind !== 'error') {
      const next = adjustRef(t.ref, change, formulaSheetId, sheetIdOf, wb)
      if (next !== null) text = next
    } else if (t.type === 'name' && t.sheet !== undefined) {
      text = adjustQualifiedName(t, change) ?? text
    }
    if (text !== t.text) changed = true
    parts.push(text)
  }
  return changed ? parts.join('') : formula
}

function adjustShaped(formula: string, shape: Shape, formulaSheetId: string, change: StructuralChange, wb: Workbook): string {
  if (!shape.refs.length || change.kind === 'renameSheet' || change.kind === 'deleteSheet') return formula
  if (change.kind !== 'moveRange' && change.sheetId !== formulaSheetId) return formula
  const own = () => formulaSheetId
  let out = ''
  let last = 0
  for (let i = 0; i < shape.refs.length; i++) {
    const next = adjustRef(shape.refs[i], change, formulaSheetId, own, wb)
    if (next === null) continue
    const s = shape.spans[2 * i]
    const e = shape.spans[2 * i + 1]
    if (next === formula.slice(s, e)) continue
    out += formula.slice(last, s) + next
    last = e
  }
  return last ? out + formula.slice(last) : formula
}

function sameName(a: string | undefined, b: string): boolean {
  return a !== undefined && a.toLowerCase() === b.toLowerCase()
}

function adjustQualifiedName(t: Token, change: StructuralChange): string | null {
  const name = t.value as string
  if (change.kind === 'renameSheet' && sameName(t.sheet, change.oldName)) return `${quoteSheetName(change.newName)}!${name}`
  if (change.kind === 'deleteSheet' && sameName(t.sheet, change.name)) return REF_ERR
  return null
}

/** Returns new text for the reference, or null when unchanged. */
function adjustRef(
  info: RefInfo,
  change: StructuralChange,
  formulaSheetId: string,
  sheetIdOf: (info: { sheet?: string }) => string | undefined,
  wb: Workbook
): string | null {
  switch (change.kind) {
    case 'renameSheet': {
      const a = sameName(info.sheet, change.oldName)
      const b = sameName(info.sheet2, change.oldName)
      if (!a && !b) return null
      return render({ ...info, sheet: a ? change.newName : info.sheet, sheet2: b ? change.newName : info.sheet2 })
    }
    case 'deleteSheet': {
      if (info.sheet2 !== undefined) {
        // 3D reference: move a deleted endpoint inward
        const a = sameName(info.sheet, change.name)
        const b = sameName(info.sheet2, change.name)
        if (!a && !b) return null
        const names = wb.sheets.map((s) => s.name)
        const ia = names.findIndex((n) => n.toLowerCase() === info.sheet!.toLowerCase())
        const ib = names.findIndex((n) => n.toLowerCase() === info.sheet2!.toLowerCase())
        if (ia < 0 || ib < 0 || ia === ib) return REF_ERR
        const dir = ia < ib ? 1 : -1
        const na = a ? names[ia + dir] : info.sheet
        const nb = b ? names[ib - dir] : info.sheet2
        if (na === undefined || nb === undefined) return REF_ERR
        if (na.toLowerCase() === nb.toLowerCase()) return render({ ...info, sheet: na, sheet2: undefined })
        return render({ ...info, sheet: na, sheet2: nb })
      }
      if (sameName(info.sheet, change.name)) return REF_ERR
      return null
    }
    case 'insertRows':
    case 'deleteRows':
    case 'insertCols':
    case 'deleteCols': {
      if (info.sheet2 !== undefined) return null
      if (sheetIdOf(info) !== change.sheetId) return null
      const next = bandChange(info, change)
      if (!next) return prefixOf(info) + REF_ERR
      if (next === info) return null
      if (next.r1 === info.r1 && next.r2 === info.r2 && next.c1 === info.c1 && next.c2 === info.c2) return null
      return render(next)
    }
    case 'shiftCells': {
      if (info.sheet2 !== undefined || sheetIdOf(info) !== change.sheetId) return null
      const rows = change.axis === 'row'
      if (info.kind === 'cols' || info.kind === 'rows') return null
      // Only references lying wholly on the shifted lines move (Excel leaves wider ranges alone).
      if (rows ? info.c1 < change.from || info.c2 > change.to : info.r1 < change.from || info.r2 > change.to) return null
      const kind = change.insert ? (rows ? 'insertRows' : 'insertCols') : rows ? 'deleteRows' : 'deleteCols'
      const next = bandChange(info, { kind, sheetId: change.sheetId, at: change.at, count: change.count })
      if (!next) return prefixOf(info) + REF_ERR
      if (next.r1 === info.r1 && next.r2 === info.r2 && next.c1 === info.c1 && next.c2 === info.c2) return null
      return render(next)
    }
    case 'moveRange': {
      if (info.sheet2 !== undefined) return null
      const target = sheetIdOf(info)
      const f = change.from
      const inFrom =
        target === change.sheetId && info.r1 >= f.start.row && info.r2 <= f.end.row && info.c1 >= f.start.col && info.c2 <= f.end.col
      if (inFrom && info.kind !== 'cols' && info.kind !== 'rows') {
        const moved: RefInfo = {
          ...info,
          r1: info.r1 + change.dRow,
          r2: info.r2 + change.dRow,
          c1: info.c1 + change.dCol,
          c2: info.c2 + change.dCol
        }
        if (change.toSheetId !== change.sheetId) {
          const toName = wb.getSheet(change.toSheetId)?.name
          if (change.toSheetId === formulaSheetId && info.sheet === undefined) moved.sheet = undefined
          else moved.sheet = toName
        }
        return render(moved)
      }
      // references to cells overwritten by the move become #REF!
      if (target === change.toSheetId && info.kind === 'cell') {
        const dr1 = f.start.row + change.dRow
        const dr2 = f.end.row + change.dRow
        const dc1 = f.start.col + change.dCol
        const dc2 = f.end.col + change.dCol
        const inDest = info.r1 >= dr1 && info.r1 <= dr2 && info.c1 >= dc1 && info.c1 <= dc2
        if (inDest && !inFrom) return prefixOf(info) + REF_ERR
      }
      return null
    }
  }
}

/**
 * Formula text for copying/filling a formula from `from` to `to`:
 * relative references shift, absolute ones stay; out-of-sheet references become #REF!.
 */
export function translateFormulaText(formula: string, from: CellAddress, to: CellAddress): string {
  const dr = to.row - from.row
  const dc = to.col - from.col
  if (dr === 0 && dc === 0) return formula
  const tokens = tokenize(formula)
  let changed = false
  const parts: string[] = []
  for (const t of tokens) {
    let text = t.text
    if (t.type === 'ref' && t.ref && t.ref.kind !== 'error') {
      const next = shiftRef(t.ref, dr, dc)
      text = next ? render(next) : prefixOf(t.ref) + REF_ERR
      if (next && sameInfo(next, t.ref)) text = t.text
    }
    if (text !== t.text) changed = true
    parts.push(text)
  }
  return changed ? parts.join('') : formula
}

function sameInfo(a: RefInfo, b: RefInfo): boolean {
  return a.r1 === b.r1 && a.r2 === b.r2 && a.c1 === b.c1 && a.c2 === b.c2
}

function shiftRef(info: RefInfo, dr: number, dc: number): RefInfo | null {
  let { r1, r2, c1, c2, ar1, ar2, ac1, ac2 } = info
  if (info.kind !== 'cols') {
    if (!ar1) r1 += dr
    if (!ar2) r2 += dr
  }
  if (info.kind !== 'rows') {
    if (!ac1) c1 += dc
    if (!ac2) c2 += dc
  }
  if (info.kind === 'cell') {
    r2 = r1
    c2 = c1
  }
  if (r1 < 0 || r2 < 0 || c1 < 0 || c2 < 0 || r1 >= MAX_ROWS || r2 >= MAX_ROWS || c1 >= MAX_COLS || c2 >= MAX_COLS) return null
  if (r1 > r2) {
    ;[r1, r2] = [r2, r1]
    ;[ar1, ar2] = [ar2, ar1]
  }
  if (c1 > c2) {
    ;[c1, c2] = [c2, c1]
    ;[ac1, ac2] = [ac2, ac1]
  }
  return { ...info, r1, r2, c1, c2, ar1, ar2, ac1, ac2 }
}

/**
 * adjustFormulaText for a sequence of structural changes, tokenizing the formula once (carrying
 * formula text across many band edits). Same result as applying adjustFormulaText change by change.
 */
export function adjustFormulaSteps(formula: string, formulaSheetId: string, changes: StructuralChange[], wb: Workbook): string {
  if (changes.length === 1) return adjustFormulaText(formula, formulaSheetId, changes[0], wb)
  const shape = scanShape(formula)
  if (shape && isVerifiedShape(shape)) {
    for (const c of changes) formula = adjustFormulaText(formula, formulaSheetId, c, wb)
    return formula
  }
  const tokens = tokenize(formula)
  let changed = false
  const parts: string[] = []
  const sheetIdOf = (info: { sheet?: string }): string | undefined =>
    info.sheet === undefined ? formulaSheetId : wb.getSheetByName(info.sheet)?.id
  for (const t of tokens) {
    let text = t.text
    if (t.type === 'ref' && t.ref && t.ref.kind !== 'error') {
      let info: RefInfo | undefined = t.ref
      for (const c of changes) {
        if (!info || info.kind === 'error') break
        const next = adjustRef(info, c, formulaSheetId, sheetIdOf, wb)
        if (next === null) continue
        text = next
        info = tokenize(next).find((x) => x.type === 'ref')?.ref
      }
    } else if (t.type === 'name' && t.sheet !== undefined) {
      for (const c of changes) text = adjustQualifiedName(t, c) ?? text
    }
    if (text !== t.text) changed = true
    parts.push(text)
  }
  return changed ? parts.join('') : formula
}

/** Where lines went in one step: `span` like a range moves, null when all of it was deleted. */
export interface LineMap { span(start: number, end: number): [number, number] | null }
/** adjustFormulaText for any number of inserted and deleted lines at once; `of`: those of the sheet a reference names (undefined: the formula's own). */
export function adjustFormulaLines(formula: string, of: (sheet: string | undefined) => { rows?: LineMap; cols?: LineMap } | undefined): string {
  let changed = false
  const text = tokenize(formula).map((t) => {
    if (t.type !== 'ref' || !t.ref || t.ref.kind === 'error' || t.ref.sheet2 !== undefined) return t.text
    const i = t.ref, m = of(i.sheet)
    if (!m) return t.text
    const r = m.rows && i.kind !== 'cols' ? m.rows.span(i.r1, i.r2) : [i.r1, i.r2], c = m.cols && i.kind !== 'rows' ? m.cols.span(i.c1, i.c2) : [i.c1, i.c2]
    if (r && c && r[0] === i.r1 && r[1] === i.r2 && c[0] === i.c1 && c[1] === i.c2) return t.text
    changed = true
    return r && c ? render({ ...i, r1: r[0], r2: r[1], c1: c[0], c2: c[1] }) : prefixOf(i) + REF_ERR
  }).join('')
  return changed ? text : formula
}
