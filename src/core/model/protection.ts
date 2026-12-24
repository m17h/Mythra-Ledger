/**
 * Sheet and workbook protection: what it allows, in one place. `Workbook` asks `checkMutation` before
 * every change a user or Claude makes, so no route can go around it; commands that a permission allows
 * as a whole (insert rows, sort, filter ...) check here first and then run in `wb.unguarded`.
 */
import { MAX_COLS, MAX_ROWS, rangeContains, type RangeAddress } from './address'
import type { Sheet } from './sheet'
import type { PasswordCheck, ProtectedRange, SheetProps, SheetProtection } from './types'
import type { Workbook } from './workbook'
import { showLinks } from '../links/text'

export const PROTECTED_CELL = 'The cell or chart you’re trying to change is on a protected sheet. To make a change, unprotect the sheet. You might be requested to enter a password.'
export const PROTECTED_WORKBOOK = 'Workbook is protected and cannot be changed.'
export const MARKED_FINAL = 'This workbook is marked as final, which discourages editing. Choose Edit Anyway to change it.'
export const NEEDS_PASSWORD = 'A password is needed to remove this protection.'
const LOCKED_IN_BAND = (what: string) => `You are trying to delete a ${what} that contains a locked cell. Locked cells cannot be deleted while the worksheet is protected. To delete it, unprotect the sheet.`

/** Whether an error message is one of these. */
export const isRefusal = (text: string): boolean => [PROTECTED_CELL, PROTECTED_WORKBOOK, MARKED_FINAL, NEEDS_PASSWORD, LOCKED_IN_BAND('row'), LOCKED_IN_BAND('column')].includes(text)

/** What a user may be allowed to do on a protected sheet, in the order of Excel's dialog. */
export const PERMISSIONS = [
  ['allowSelectLockedCells', 'Select locked cells'],
  ['allowSelectUnlockedCells', 'Select unlocked cells'],
  ['allowFormatCells', 'Format cells'],
  ['allowFormatColumns', 'Format columns'],
  ['allowFormatRows', 'Format rows'],
  ['allowInsertColumns', 'Insert columns'],
  ['allowInsertRows', 'Insert rows'],
  ['allowInsertHyperlinks', 'Insert hyperlinks'],
  ['allowDeleteColumns', 'Delete columns'],
  ['allowDeleteRows', 'Delete rows'],
  ['allowSort', 'Sort'],
  ['allowAutoFilter', 'Use AutoFilter'],
  ['allowPivotTables', 'Use PivotTable & PivotChart'],
  ['allowEditObjects', 'Edit objects'],
  ['allowEditScenarios', 'Edit scenarios']
] as const satisfies readonly (readonly [keyof SheetProtection, string])[]
export type Permission = (typeof PERMISSIONS)[number][0]

/** `null`: the sheet is not protected and everything goes. */
export const protectionOf = (sheet: Sheet | undefined): SheetProtection | null => (sheet?.props.protection?.enabled ? sheet.props.protection : null)

export function permits(p: SheetProtection | null, what: Permission): boolean {
  if (!p) return true
  // Selecting is allowed unless the file says otherwise; with only locked cells excluded, unlocked ones stay.
  if (what === 'allowSelectLockedCells' || what === 'allowSelectUnlockedCells') return p[what] !== false
  return p[what] === true
}

export const hasPassword = (p: { password?: PasswordCheck; passwordHash?: string } | null | undefined): boolean => !!(p?.password || p?.passwordHash)

const unlockKey = (sheetId: string, r: ProtectedRange) => `${sheetId}|${r.id}`
/** The range needs no password, or it was given in this session. */
export const rangeOpen = (wb: Workbook, sheetId: string, r: ProtectedRange): boolean => !r.password || wb.openRanges.has(unlockKey(sheetId, r))
export const openRange = (wb: Workbook, sheetId: string, r: ProtectedRange): void => void wb.openRanges.add(unlockKey(sheetId, r))

/** Allow Edit Ranges the cell lies in. */
export const editRangesAt = (sheet: Sheet, row: number, col: number): ProtectedRange[] =>
  sheet.props.protectedRanges?.filter((p) => p.ranges.some((r) => rangeContains(r, { row, col }))) ?? []

/** The cell's own Locked setting (on unless switched off); says nothing about protection. */
export const lockedStyle = (wb: Workbook, styleId: number | undefined): boolean => wb.styles.get(styleId).protection?.locked !== false

/** The sheet is protected and the contents of this cell cannot be changed. */
export function isCellLocked(wb: Workbook, sheet: Sheet, row: number, col: number): boolean {
  if (!protectionOf(sheet) || !lockedStyle(wb, sheet.styleIdAt(row, col))) return false
  return !editRangesAt(sheet, row, col).some((r) => rangeOpen(wb, sheet.id, r))
}

/** Whether the protection lets this cell be selected (a cell of an edit range is: its password may be given). */
export function isSelectable(wb: Workbook, sheet: Sheet, row: number, col: number): boolean {
  const p = protectionOf(sheet)
  if (!p || permits(p, 'allowSelectLockedCells')) return true
  return permits(p, 'allowSelectUnlockedCells') && (!lockedStyle(wb, sheet.styleIdAt(row, col)) || editRangesAt(sheet, row, col).length > 0)
}

/** The formula of this cell must not be shown to anybody: marked Hidden on a protected sheet. */
export function isFormulaHidden(wb: Workbook, sheet: Sheet, row: number, col: number): boolean {
  return !!protectionOf(sheet) && wb.styles.get(sheet.styleIdAt(row, col)).protection?.hidden === true
}

/** The formula of a cell for showing it to somebody (links with their paths); undefined for values and for hidden formulas. */
export function shownFormula(wb: Workbook, sheet: Sheet | undefined, row: number, col: number): string | undefined {
  const f = sheet?.getCell(row, col)?.formula
  return f !== undefined && isFormulaHidden(wb, sheet!, row, col) ? undefined : f && showLinks(wb.links, f)
}

/**
 * Whether any cell of `range`, empty ones included, is locked. Looks only at stored cells and at row
 * and column formats, so whole rows and columns are cheap.
 */
export function anyLocked(wb: Workbook, sheet: Sheet, range: RangeAddress): boolean {
  if (!protectionOf(sheet)) return false
  const { start: a, end: b } = range
  if ((b.row - a.row + 1) * (b.col - a.col + 1) <= 4096 || sheet.props.protectedRanges?.length) {
    // Edit ranges are looked at cell by cell, within reason.
    if ((b.row - a.row + 1) * (b.col - a.col + 1) <= 1_000_000) {
      for (let r = a.row; r <= b.row; r++) for (let c = a.col; c <= b.col; c++) if (isCellLocked(wb, sheet, r, c)) return true
      return false
    }
  }
  const inCol = new Map<number, number>(), inRow = new Map<number, number>()
  const styledRow = (r: number) => !!sheet.rowStyles.get(r)
  for (const [at] of sheet.cellsInRange(range)) {
    if (lockedStyle(wb, sheet.styleIdAt(at.row, at.col))) return true
    if (styledRow(at.row)) inRow.set(at.row, (inRow.get(at.row) ?? 0) + 1)
    else inCol.set(at.col, (inCol.get(at.col) ?? 0) + 1)
  }
  let plainRows = b.row - a.row + 1
  for (const [r, id] of sheet.rowStyles) {
    if (r < a.row || r > b.row || !id) continue
    plainRows--
    if (lockedStyle(wb, id) && (inRow.get(r) ?? 0) < b.col - a.col + 1) return true
  }
  if (plainRows) for (let c = a.col; c <= b.col; c++) if (lockedStyle(wb, sheet.colStyles.get(c)) && (inCol.get(c) ?? 0) < plainRows) return true
  return false
}

// ----- checks for commands ---------------------------------------------------------------------------

/** Protection applies to what follows (a workbook marked as final takes no change at all). */
function applies(wb: Workbook): boolean {
  if (!wb.guards) return false
  if (wb.props.final) throw new Error(MARKED_FINAL)
  return true
}

/** Throws unless the sheet is unprotected or grants `what`. */
export function assertPermitted(wb: Workbook, sheetId: string, what: Permission): void {
  if (applies(wb) && !permits(protectionOf(wb.getSheet(sheetId)), what)) throw new Error(PROTECTED_CELL)
}

/** Throws when the contents of a cell of `range` may not change. */
export function assertUnlocked(wb: Workbook, sheetId: string, range: RangeAddress): void {
  const sheet = wb.getSheet(sheetId)
  if (applies(wb) && sheet && anyLocked(wb, sheet, range)) throw new Error(PROTECTED_CELL)
}

/** For commands no permission covers (tables, outlines, merging, data tools ...). */
export function assertUnprotected(wb: Workbook, sheetId: string): void {
  if (applies(wb) && protectionOf(wb.getSheet(sheetId))) throw new Error(PROTECTED_CELL)
}

export function assertStructure(wb: Workbook): void {
  if (applies(wb) && wb.props.protection?.structure) throw new Error(PROTECTED_WORKBOOK)
}

/** Inserting needs its permission; deleting also that no cell of the lines is locked, as in Excel. */
export function assertBandAllowed(wb: Workbook, sheet: Sheet, axis: 'row' | 'col', at: number, count: number, insert: boolean): void {
  if (!applies(wb) || !protectionOf(sheet)) return
  assertPermitted(wb, sheet.id, insert ? (axis === 'row' ? 'allowInsertRows' : 'allowInsertColumns') : axis === 'row' ? 'allowDeleteRows' : 'allowDeleteColumns')
  if (insert) return
  const last = at + count - 1
  const band = axis === 'row' ? { start: { row: at, col: 0 }, end: { row: last, col: MAX_COLS - 1 } } : { start: { row: 0, col: at }, end: { row: MAX_ROWS - 1, col: last } }
  if (anyLocked(wb, sheet, band)) throw new Error(LOCKED_IN_BAND(axis === 'row' ? 'row' : 'column'))
}

// ----- the guard -------------------------------------------------------------------------------------

export type Mutation =
  | { kind: 'cell'; sheet: Sheet; row: number; col: number; content: boolean }
  | { kind: 'style'; sheet: Sheet; before: number | undefined; after: number | undefined }
  | { kind: 'rowSize' | 'colSize' | 'comment' | 'other'; sheet: Sheet }
  | { kind: 'link'; sheet: Sheet; row: number; col: number }
  | { kind: 'band'; sheet: Sheet; axis: 'row' | 'col'; at: number; count: number; insert: boolean }
  | { kind: 'prop'; sheet: Sheet; key: keyof SheetProps; before: unknown; after: unknown }
  | { kind: 'structure' }

/** Sheet settings that are not part of what protection protects. */
const FREE: ReadonlySet<keyof SheetProps> = new Set(['view', 'zoom', 'viewZooms', 'showGridlines', 'showHeaders', 'hideOutline', 'rightToLeft', 'freeze', 'split', 'print', 'watches', 'ignoredErrors'])
/** ... that belong to the workbook's structure. */
const STRUCTURE: ReadonlySet<keyof SheetProps> = new Set(['name', 'hidden', 'tabColor'])
const PROP_PERMISSION: Partial<Record<keyof SheetProps, Permission>> = {
  charts: 'allowEditObjects', images: 'allowEditObjects', shapes: 'allowEditObjects', pivots: 'allowPivotTables', scenarios: 'allowEditScenarios',
  conditionalFormats: 'allowFormatCells', defaultRowHeight: 'allowFormatRows', hiddenFrom: 'allowFormatRows', defaultColWidth: 'allowFormatColumns', sortState: 'allowSort'
}

/** Only objects switched to "not locked" differ between two lists of drawing objects: anybody may change or delete those. */
function onlyUnlocked(before: unknown, after: unknown): boolean {
  type Item = { id: string; locked?: boolean }
  const was = new Map(((before ?? []) as Item[]).map((o) => [o.id, o])), now = new Map(((after ?? []) as Item[]).map((o) => [o.id, o]))
  for (const id of new Set([...was.keys(), ...now.keys()])) {
    const a = was.get(id), b = now.get(id)
    if (a !== b && JSON.stringify(a) !== JSON.stringify(b) && (a?.locked !== false || (b && b.locked !== false))) return false
  }
  return true
}

/** Refuse (throw) a change that protection does not allow. Only called for changes by the user or Claude. */
export function checkMutation(wb: Workbook, m: Mutation): void {
  if (wb.props.final && !(m.kind === 'prop' && VIEW.has(m.key))) throw new Error(MARKED_FINAL)
  if (m.kind === 'structure') return assertStructure(wb)
  if (m.kind === 'prop') {
    if (STRUCTURE.has(m.key)) return assertStructure(wb)
    // Protection comes and goes through commands/protection.ts, which asks for the password.
    if (m.key === 'protection') {
      if (hasPassword(protectionOf(m.sheet))) throw new Error(NEEDS_PASSWORD)
      return
    }
  }
  const p = protectionOf(m.sheet)
  if (!p) return
  const need = (what: Permission) => { if (!permits(p, what)) throw new Error(PROTECTED_CELL) }
  switch (m.kind) {
    case 'cell':
      if (m.content) { if (isCellLocked(wb, m.sheet, m.row, m.col)) throw new Error(PROTECTED_CELL) }
      else if (!permits(p, 'allowFormatCells') && isCellLocked(wb, m.sheet, m.row, m.col)) throw new Error(PROTECTED_CELL)
      return
    case 'style': {
      need('allowFormatCells')
      // Formatting may be allowed, unlocking cells with it is not (Excel leaves out the Protection tab).
      const a = wb.styles.get(m.before).protection, b = wb.styles.get(m.after).protection
      if ((a?.locked !== false) !== (b?.locked !== false) || !!a?.hidden !== !!b?.hidden) throw new Error(PROTECTED_CELL)
      return
    }
    case 'rowSize': return need('allowFormatRows')
    case 'colSize': return need('allowFormatColumns')
    case 'comment': return need('allowEditObjects')
    case 'link':
      need('allowInsertHyperlinks')
      if (isCellLocked(wb, m.sheet, m.row, m.col)) throw new Error(PROTECTED_CELL)
      return
    case 'band': return assertBandAllowed(wb, m.sheet, m.axis, m.at, m.count, m.insert)
    case 'prop': {
      if (FREE.has(m.key) || JSON.stringify(m.before) === JSON.stringify(m.after)) return
      const what = PROP_PERMISSION[m.key]
      if (!what) throw new Error(PROTECTED_CELL)
      if (what === 'allowEditObjects' && onlyUnlocked(m.before, m.after)) return
      return need(what)
    }
    default: throw new Error(PROTECTED_CELL)
  }
}
/** Looking at a final workbook is not editing it. */
const VIEW: ReadonlySet<keyof SheetProps> = new Set(['view', 'zoom', 'viewZooms', 'showGridlines', 'showHeaders', 'hideOutline', 'rightToLeft', 'watches'])
