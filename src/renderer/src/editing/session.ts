/**
 * Cell editing session: begin / commit / cancel, plus formula point mode.
 */
import { normalizeRange, type CellAddress } from '@core/model/address'
import { cmd } from '../host/cmd'
import { fillCmd } from '../host/cmd'
const { fillSelectionInput } = fillCmd
import { sameFormat } from '@core/model/styles'
import { spliceRuns } from '@core/model/richText'
import { isCellLocked as cellLocked, isFormulaHidden, MARKED_FINAL, PROTECTED_CELL } from '@core/model/protection'
import { askRangePassword } from '../protection/actions'
import { useDoc, activeSheet } from '../state/doc'
import { useUi, type EditState } from '../state/ui'
import { canInsertRef, refText } from '../formula/tokens'
import { focusGrid, revealCell } from '../grid/controller'
import { moveAfterCommit, hiddenOf } from '../commands/nav'
import { checkValidation } from '../grid/validation'
import { expandForMerges, stepAddr } from '../grid/selection'
import { blockIfLoading } from '../files/loadingState'
import { hostFor } from '../host/session'
import { shownText } from '../tables/tableModel'
import { pointText } from '../tables/structuredEdit'
import { useSettings } from '../state/settings'
import { foreignSigns, invariantInput } from '@core/locale/formulaText'
import { noteTyped } from '../data/links'
import { isAttached } from '../windows/attached'
import { passTyped } from '../windows/windows'
import { fitNumbers } from '../grid/fitNumbers'
import { growTables } from '../tables/growTables'

export function isCellLocked(sheetId: string, row: number, col: number): boolean {
  const wb = useDoc.getState().workbook
  const sheet = wb.getSheet(sheetId)
  return !!sheet && cellLocked(wb, sheet, row, col)
}

/** Start typing into the active cell; `text` is as the user writes it (the separators of the region). */
export function beginEdit(opts: { text?: string; mode?: 'enter' | 'edit'; source?: 'cell' | 'bar'; caret?: number } = {}): boolean {
  const doc = useDoc.getState()
  const ui = useUi.getState()
  if (ui.editing) return true
  // Read-only while a workbook is still opening: hint instead of starting an edit.
  if (blockIfLoading()) return false
  const sheet = activeSheet()
  if (sheet.props.chartSheet) return false
  let { row, col } = doc.selection.active
  const m = sheet.mergeAt(row, col)
  if (m) ({ row, col } = m.start)
  if (isCellLocked(sheet.id, row, col)) {
    // A range that a password opens asks for it, and editing starts again once it is right.
    if (!askRangePassword(sheet, row, col, () => beginEdit(opts))) void ui.showMessage('Mythra Ledger', PROTECTED_CELL)
    return false
  }
  if (doc.workbook.props.final) {
    void ui.showMessage('Mythra Ledger', MARKED_FINAL)
    return false
  }
  const original = isFormulaHidden(doc.workbook, sheet, row, col) ? '' : shownText(sheet, row, col, cmd.editText(sheet.getCell(row, col), doc.workbook.styles.get(sheet.styleIdAt(row, col)).numberFormat, doc.workbook.links))
  const text = opts.text ?? original
  // Formatting inside the text; an apostrophe shown in front of the text is not part of it.
  const own = opts.text === undefined ? cmd.cellRuns(doc.workbook, sheet.id, row, col) : undefined
  const value = own && (sheet.getValue(row, col) as string)
  const runs = own && (text === value ? own : text === "'" + value ? spliceRuns(own, value!.length, 0, 0, 1) : undefined)
  const caret = opts.caret ?? text.length
  const e: EditState = {
    sheetId: sheet.id,
    row,
    col,
    text,
    selStart: caret,
    selEnd: caret,
    mode: opts.mode ?? (opts.text !== undefined ? 'enter' : 'edit'),
    source: opts.source ?? 'cell',
    point: null,
    original,
    runs,
    originalRuns: runs,
    cellFont: doc.workbook.styles.get(sheet.styleIdAt(row, col)).font
  }
  ui.set({ editing: e, menu: null })
  revealCell({ row, col })
  return true
}

/** Append missing closing parentheses (outside strings), like Excel. */
export function autoCloseParens(text: string): string {
  let depth = 0
  let inStr = false
  for (const ch of text) {
    if (ch === '"') inStr = !inStr
    else if (!inStr && ch === '(') depth++
    else if (!inStr && ch === ')') depth = Math.max(0, depth - 1)
  }
  return depth > 0 && !inStr ? text + ')'.repeat(depth) : text
}

function finish(e: EditState): void {
  useUi.getState().set({ editing: null })
  const doc = useDoc.getState()
  if (doc.activeSheetId !== e.sheetId && doc.workbook.getSheet(e.sheetId)) doc.setActiveSheet(e.sheetId)
  focusGrid()
}

export function cancelEdit(): void {
  const e = useUi.getState().editing
  if (!e) return
  finish(e)
}

/**
 * Commit the edit. Resolves false when blocked (invalid formula or validation
 * "Stop" rule) — editing then continues.
 */
export async function commitEdit(dir: 'down' | 'up' | 'right' | 'left' | null, opts: { fill?: boolean } = {}): Promise<boolean> {
  const ui = useUi.getState()
  const e = ui.editing
  if (!e) return true
  const doc = useDoc.getState()
  const wb = doc.workbook
  const sheet = wb.getSheet(e.sheetId)
  if (!sheet) {
    finish(e)
    return true
  }
  let text = e.text
  const isFormula = text.length > 1 && text.startsWith('=')
  if (isFormula) text = autoCloseParens(text)
  const runs = isFormula ? undefined : e.runs
  if (text === e.original && !opts.fill && (!runs || sameFormat(runs, e.originalRuns ?? []))) {
    finish(e)
    if (dir) moveAfterCommit(dir)
    return true
  }
  const foreign = isFormula ? foreignSigns(text) : undefined
  // From here on in the form the workbook keeps; other text is read by the region where it is entered.
  text = invariantInput(text)
  const before = invariantInput(e.original)
  if (isFormula && wb.engine) {
    const err = foreign ?? wb.engine.validate(text.slice(1))
    if (err) {
      await ui.showMessage('Mythra Ledger', `There's a problem with this formula.\n\n${err}`)
      return false
    }
  }
  // DocumentHost: validation formulas/lists are evaluated against the authoritative workbook.
  const host = hostFor(wb)
  const failed = host
    ? (sheet.props.dataValidations.length ? await host.query<ReturnType<typeof checkValidation>>('checkValidation', { row: e.row, col: e.col, text }, { sheetId: e.sheetId, selection: doc.selection }) : null)
    : checkValidation(wb, sheet, e.row, e.col, text)
  if (failed) {
    const title = failed.errorTitle || 'Mythra Ledger'
    const msg = failed.errorMessage || 'This value doesn\'t match the data validation restrictions defined for this cell.'
    const style = failed.errorStyle ?? 'stop'
    if (style === 'stop') {
      const b = await ui.showMessage(title, msg, ['Retry', 'Cancel'])
      if (b === 'Cancel') cancelEdit()
      return false
    }
    if (style === 'warning') {
      const b = await ui.showMessage(title, msg + '\n\nContinue?', ['Yes', 'No', 'Cancel'])
      if (b === 'Cancel') {
        cancelEdit()
        return false
      }
      if (b === 'No') return false
    } else {
      const b = await ui.showMessage(title, msg, ['OK', 'Cancel'])
      if (b === 'Cancel') {
        cancelEdit()
        return false
      }
    }
  }
  const sel = doc.selection
  if (isFormula) (isAttached() ? passTyped(text, before) : noteTyped(wb, text, before))
  try {
    wb.transact('Typing', () => {
      if (opts.fill) fillSelectionInput(wb, e.sheetId, sel.ranges, { row: e.row, col: e.col }, text, undefined, runs)
      else if (runs) cmd.setCellRich(wb, e.sheetId, e.row, e.col, text, runs)
      else cmd.setCellInput(wb, e.sheetId, e.row, e.col, text)
      if (!isFormula && text.includes('\n')) {
        const r = { start: { row: e.row, col: e.col }, end: { row: e.row, col: e.col } }
        if (!wb.styles.get(sheet.styleIdAt(e.row, e.col)).alignment?.wrapText) cmd.formatRange(wb, e.sheetId, r, { alignment: { wrapText: true } })
      }
    })
  } catch (err) {
    // Part of a PivotTable or of an array (the document host reports this itself): the cell stays as it was.
    cancelEdit()
    await ui.showMessage('Mythra Ledger', err instanceof Error ? err.message : String(err))
    return false
  }
  if (text !== '') fitNumbers(e.sheetId, opts.fill ? sel.ranges : [{ start: { row: e.row, col: e.col }, end: { row: e.row, col: e.col } }])
  if (text !== '') growTables(e.sheetId, opts.fill ? sel.ranges : [{ start: { row: e.row, col: e.col }, end: { row: e.row, col: e.col } }])
  if (ui.clip && !ui.clip.cut) ui.set({ clip: null })
  finish(e)
  if (dir && !opts.fill) moveAfterCommit(dir)
  return true
}

// ---------------------------------------------------------------------------
// Point mode
// ---------------------------------------------------------------------------

/** True when clicking / arrowing should insert a reference into the formula. */
export function canPoint(e: EditState | null = useUi.getState().editing): boolean {
  if (!e || !e.text.startsWith('=')) return false
  if (e.point && e.selStart === e.point.end && e.selEnd === e.point.end) return true
  return e.selStart === e.selEnd && canInsertRef(e.text, e.selStart)
}

export function pointAt(addr: CellAddress, extend: boolean, sheetId = useDoc.getState().activeSheetId, anchorOverride?: CellAddress): void {
  const ui = useUi.getState()
  const e = ui.editing
  if (!e) return
  const wb = useDoc.getState().workbook
  const sheet = wb.getSheet(sheetId)
  if (!sheet) return
  const active = e.point && e.selStart === e.point.end ? e.point : null
  const anchor = anchorOverride ?? (extend && active ? active.anchor : addr)
  const range = expandForMerges(sheet.props.merges, normalizeRange(anchor, addr))
  const txt = (useSettings.getState().tableNamesInFormulas && pointText(sheet, range, e)) || refText(range, sheetId !== e.sheetId ? sheet.name : undefined)
  const start = active ? active.start : e.selStart
  const end = active ? active.end : e.selEnd
  const text = e.text.slice(0, start) + txt + e.text.slice(end)
  const caret = start + txt.length
  ui.patchEditing({ text, selStart: caret, selEnd: caret, point: { start, end: caret, anchor, focus: addr, sheetId } })
}

export function pointMove(dRow: number, dCol: number, extend: boolean): void {
  const e = useUi.getState().editing
  if (!e) return
  const sheetId = useDoc.getState().activeSheetId
  const sheet = activeSheet()
  const active = e.point && e.selStart === e.point.end ? e.point : null
  const base = active ? (extend ? active.focus : active.anchor) : sheetId === e.sheetId ? { row: e.row, col: e.col } : useDoc.getState().selection.active
  const next = stepAddr(base, dRow, dCol, hiddenOf(sheet))
  if (extend) pointAt(next, true, sheetId, active ? active.anchor : base)
  else pointAt(next, false, sheetId)
  revealCell(next)
}
