/**
 * Page Setup commands (Page Layout tab, Page Setup dialog, File › Print). Each is one undo step and
 * works through Workbook.setSheetProp('print', …), so Claude and the UI share the same behaviour.
 */
import type { CellAddress, RangeAddress } from '../model/address'
import type { PrintSettings } from '../model/types'
import type { ChangeOrigin, Workbook } from '../model/workbook'

interface Opts { origin?: ChangeOrigin; label?: string }

function current(wb: Workbook, sheetId: string): PrintSettings {
  const sheet = wb.getSheet(sheetId)
  if (!sheet) throw new Error(`No sheet ${sheetId}`)
  return sheet.props.print ?? {}
}

/** Drop undefined/empty values so the stored settings stay minimal (and compare cleanly). */
function clean(p: PrintSettings): PrintSettings | undefined {
  const out: Record<string, unknown> = {}
  for (const [k, v] of Object.entries(p)) {
    if (v === undefined || v === null || v === '') continue
    if (Array.isArray(v) && !v.length && (k === 'rowBreaks' || k === 'colBreaks')) continue
    out[k] = v
  }
  return Object.keys(out).length ? (out as PrintSettings) : undefined
}

function write(wb: Workbook, sheetId: string, next: PrintSettings, label: string, opts?: Opts): void {
  const value = clean(next)
  if (JSON.stringify(value ?? null) === JSON.stringify(clean(current(wb, sheetId)) ?? null)) return
  wb.transact(opts?.label ?? label, () => wb.setSheetProp(sheetId, 'print', value), opts?.origin ?? 'user')
}

/** Merge `patch` into the sheet's page setup. Pass `undefined` for a key to clear it. */
export function setPrintSettings(wb: Workbook, sheetId: string, patch: Partial<PrintSettings>, opts?: Opts): void {
  write(wb, sheetId, { ...current(wb, sheetId), ...patch }, 'Page Setup', opts)
}

/** Replace the whole page setup (Page Setup dialog OK). */
export function replacePrintSettings(wb: Workbook, sheetId: string, next: PrintSettings, opts?: Opts): void {
  write(wb, sheetId, { ...next }, 'Page Setup', opts)
}

/** Set (one range or several, e.g. a Ctrl+click selection) or clear the print area. */
export function setPrintArea(wb: Workbook, sheetId: string, range: RangeAddress | RangeAddress[] | undefined, opts?: Opts): void {
  const all = range === undefined ? [] : Array.isArray(range) ? range : [range]
  write(wb, sheetId, { ...current(wb, sheetId), printArea: all[0], extraPrintAreas: all.length > 1 ? all.slice(1) : undefined }, all.length ? 'Set Print Area' : 'Clear Print Area', opts)
}

/** Add to Print Area: extend an existing print area with more ranges (each prints on its own pages). */
export function addToPrintArea(wb: Workbook, sheetId: string, ranges: RangeAddress[], opts?: Opts): void {
  const p = current(wb, sheetId)
  const all = [...(p.printArea ? [p.printArea, ...(p.extraPrintAreas ?? [])] : []), ...ranges]
  setPrintArea(wb, sheetId, all, { label: 'Add to Print Area', ...opts })
}

const sorted = (xs: Iterable<number>) => [...new Set(xs)].filter(n => Number.isInteger(n) && n > 0).sort((a, b) => a - b)

/**
 * Insert Page Break (Excel): with a whole row selected the break goes above it, with a whole column
 * left of it, otherwise both above and left of the active cell. Row/column 0 never take a break.
 */
export function insertPageBreak(wb: Workbook, sheetId: string, at: Partial<CellAddress>, opts?: Opts): void {
  const p = current(wb, sheetId)
  const next: PrintSettings = { ...p }
  if (at.row !== undefined && at.row > 0) next.rowBreaks = sorted([...(p.rowBreaks ?? []), at.row])
  if (at.col !== undefined && at.col > 0) next.colBreaks = sorted([...(p.colBreaks ?? []), at.col])
  write(wb, sheetId, next, 'Insert Page Break', opts)
}

/** Remove the manual break(s) above the active row and left of the active column. */
export function removePageBreak(wb: Workbook, sheetId: string, at: Partial<CellAddress>, opts?: Opts): void {
  const p = current(wb, sheetId)
  write(wb, sheetId, {
    ...p,
    rowBreaks: at.row === undefined ? p.rowBreaks : (p.rowBreaks ?? []).filter(r => r !== at.row),
    colBreaks: at.col === undefined ? p.colBreaks : (p.colBreaks ?? []).filter(c => c !== at.col)
  }, 'Remove Page Break', opts)
}

export function resetPageBreaks(wb: Workbook, sheetId: string, opts?: Opts): void {
  write(wb, sheetId, { ...current(wb, sheetId), rowBreaks: undefined, colBreaks: undefined }, 'Reset All Page Breaks', opts)
}

/** Whether a manual break sits exactly at the active row/column (enables Remove Page Break). */
export function hasPageBreakAt(print: PrintSettings | undefined, at: CellAddress): boolean {
  return !!print && (!!print.rowBreaks?.includes(at.row) || !!print.colBreaks?.includes(at.col))
}

/** Shift manual breaks when rows/columns are inserted or deleted (used by structural commands). */
export function shiftBreaks(breaks: number[] | undefined, at: number, count: number, insert: boolean): number[] | undefined {
  if (!breaks?.length) return breaks
  const out: number[] = []
  for (const b of breaks) {
    if (insert) out.push(b >= at ? b + count : b)
    else if (b < at) out.push(b)
    else if (b >= at + count) out.push(b - count)
    else if (at > 0) out.push(at) // the break line survives at the deletion point
  }
  const next = sorted(out)
  return next.length ? next : undefined
}
