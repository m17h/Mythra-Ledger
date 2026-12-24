/** Defined names: which ones are valid, defining and changing them, and Create from Selection. */
import { formatAddress, MAX_COLS, MAX_ROWS, parseAddress, parseSheetRange, quoteSheetName, type RangeAddress } from '../model/address'
import type { DefinedName } from '../model/types'
import type { Workbook } from '../model/workbook'
import type { CmdOpts } from './index'
import { typedFormula } from './links'

const sameName = (a: string, b: string) => a.toLowerCase() === b.toLowerCase()

/** Why `name` cannot be a defined name, or null. The rules are Excel's. */
export function nameProblem(wb: Workbook, name: string, scopeSheetId?: string, except?: DefinedName): string | null {
  const n = name.trim()
  if (!n) return 'Type a name.'
  if (n.length > 255) return 'A name can have at most 255 characters.'
  if (!/^[\p{L}_\\][\p{L}\p{N}\p{M}_.\\?]*$/u.test(n)) return `"${n}" is not a valid name. A name starts with a letter or an underscore and has no spaces or other special characters.`
  if (/^(TRUE|FALSE)$/i.test(n)) return `"${n}" cannot be used as a name.`
  if (looksLikeReference(n)) return `"${n}" cannot be used as a name because it looks like a cell reference.`
  for (const s of wb.sheets) if (s.props.tables.some((t) => sameName(t.name, n))) return `"${n}" is already the name of a table.`
  if (wb.names.some((x) => x !== except && sameName(x.name, n) && x.scopeSheetId === scopeSheetId)) return `The name "${n}" already exists.`
  return null
}

function looksLikeReference(n: string): boolean {
  if (/^[RC]\d*$|^R\d*C\d*$/i.test(n)) return true
  const a = parseAddress(n)
  return !!a && a.row < MAX_ROWS && a.col < MAX_COLS
}

/** The name a formula on `sheetId` means: its own sheet's first, then the workbook's. */
export function findName(wb: Workbook, name: string, sheetId?: string): DefinedName | undefined {
  return (sheetId ? wb.names.find((n) => n.scopeSheetId === sheetId && sameName(n.name, name)) : undefined) ?? wb.names.find((n) => !n.scopeSheetId && sameName(n.name, name))
}

/** The cells a name stands for, when it is a plain reference. */
export function nameRange(wb: Workbook, n: DefinedName): { sheetId: string; range: RangeAddress } | null {
  const ref = parseSheetRange(n.formula.replace(/^=/, '').replace(/\$/g, ''))
  if (!ref) return null
  const sheet = ref.sheet ? wb.getSheetByName(ref.sheet) : wb.getSheet(n.scopeSheetId ?? '')
  return sheet ? { sheetId: sheet.id, range: ref.range } : null
}

/** `Sheet1!$A$1:$B$2`; whole columns and rows keep their short form, `Sheet1!$A:$B`. */
export function absoluteRef(wb: Workbook, sheetId: string, r: RangeAddress): string {
  const colName = (c: number) => formatAddress({ row: 0, col: c }).replace(/\d+$/, '')
  const a = formatAddress(r.start, true, true)
  const text = r.start.row === r.end.row && r.start.col === r.end.col ? a
    : r.start.row === 0 && r.end.row === MAX_ROWS - 1 ? `$${colName(r.start.col)}:$${colName(r.end.col)}`
      : r.start.col === 0 && r.end.col === MAX_COLS - 1 ? `$${r.start.row + 1}:$${r.end.row + 1}`
        : `${a}:${formatAddress(r.end, true, true)}`
  return `${quoteSheetName(wb.getSheet(sheetId)?.name ?? '')}!${text}`
}

export interface NameInput {
  name: string
  formula: string
  scopeSheetId?: string
  comment?: string
}

/** Add a name, or change `replace` (given by its current name and scope). */
export function defineName(wb: Workbook, input: NameInput, replace?: { name: string; scopeSheetId?: string }, opts?: CmdOpts): void {
  const old = replace && wb.names.find((n) => sameName(n.name, replace.name) && n.scopeSheetId === replace.scopeSheetId)
  if (replace && !old) throw new Error(`The name "${replace.name}" no longer exists.`)
  const name = input.name.trim()
  const problem = nameProblem(wb, name, input.scopeSheetId, old)
  if (problem) throw new Error(problem)
  const formula = input.formula.trim().replace(/^=/, '')
  if (!formula) throw new Error('Type what the name refers to.')
  const bad = wb.engine?.validate(formula)
  if (bad) throw new Error(bad)
  const next: DefinedName = { name, formula, ...(input.scopeSheetId ? { scopeSheetId: input.scopeSheetId } : {}), ...(input.comment?.trim() ? { comment: input.comment.trim() } : {}) }
  wb.transact(opts?.label ?? (old ? 'Edit name' : 'Define name'), () => {
    next.formula = typedFormula(wb, next.formula)
    wb.setNames(old ? wb.names.map((n) => (n === old ? next : n)) : [...wb.names, next])
  }, opts?.origin ?? 'user')
}

export function deleteNames(wb: Workbook, list: { name: string; scopeSheetId?: string }[], opts?: CmdOpts): void {
  const gone = (n: DefinedName) => list.some((x) => sameName(x.name, n.name) && x.scopeSheetId === n.scopeSheetId)
  if (!wb.names.some(gone)) return
  wb.transact(opts?.label ?? 'Delete name', () => wb.setNames(wb.names.filter((n) => !gone(n))), opts?.origin ?? 'user')
}

export interface CreateNamesFrom {
  top?: boolean
  left?: boolean
  bottom?: boolean
  right?: boolean
}

/** A label as a name, as Excel turns it: "Net Pay" is Net_Pay, "Q1" is Q1_. Null when it cannot be one. */
export function labelToName(label: unknown): string | null {
  if (typeof label !== 'string' || !label.trim() || /^(TRUE|FALSE)$/i.test(label.trim())) return null
  let n = label.trim().replace(/[^\p{L}\p{N}\p{M}_.\\?]/gu, '_')
  if (!/^[\p{L}_\\]/u.test(n)) n = '_' + n
  if (looksLikeReference(n)) n += '_'
  return n.slice(0, 255)
}

/** The names Create from Selection would make, and which of them exist already. */
export function namesFromSelection(wb: Workbook, sheetId: string, r: RangeAddress, from: CreateNamesFrom): { names: { name: string; range: RangeAddress }[]; existing: string[] } {
  const sheet = wb.getSheet(sheetId)
  const names = new Map<string, { name: string; range: RangeAddress }>()
  if (!sheet) return { names: [], existing: [] }
  const r1 = r.start.row + (from.top ? 1 : 0), r2 = r.end.row - (from.bottom ? 1 : 0)
  const c1 = r.start.col + (from.left ? 1 : 0), c2 = r.end.col - (from.right ? 1 : 0)
  const add = (label: unknown, range: RangeAddress) => {
    const name = labelToName(label)
    if (name && !names.has(name.toLowerCase())) names.set(name.toLowerCase(), { name, range })
  }
  const used = sheet.usedRange()
  if (used && r1 <= r2) for (const row of [from.top ? r.start.row : -1, from.bottom ? r.end.row : -1]) {
    if (row >= 0) for (let col = c1; col <= Math.min(c2, used.end.col); col++) add(sheet.getValue(row, col), { start: { row: r1, col }, end: { row: r2, col } })
  }
  if (used && c1 <= c2) for (const col of [from.left ? r.start.col : -1, from.right ? r.end.col : -1]) {
    if (col >= 0) for (let row = r1; row <= Math.min(r2, used.end.row); row++) add(sheet.getValue(row, col), { start: { row, col: c1 }, end: { row, col: c2 } })
  }
  const list = [...names.values()]
  return { names: list, existing: list.filter((n) => wb.names.some((x) => !x.scopeSheetId && sameName(x.name, n.name))).map((n) => n.name) }
}

/** Which edges of a selection look like labels. */
export function guessNameEdges(wb: Workbook, sheetId: string, r: RangeAddress): CreateNamesFrom {
  const sheet = wb.getSheet(sheetId)
  if (!sheet) return {}
  const text = (row: number, col: number) => { const v = sheet.getValue(row, col); return typeof v === 'string' && v !== '' }
  const multiRow = r.end.row > r.start.row, multiCol = r.end.col > r.start.col
  let top = multiRow, left = multiCol
  const cEnd = Math.min(r.end.col, r.start.col + 200), rEnd = Math.min(r.end.row, r.start.row + 200)
  for (let c = r.start.col + (multiCol ? 1 : 0); c <= cEnd && top; c++) top = text(r.start.row, c)
  for (let row = r.start.row + (multiRow ? 1 : 0); row <= rEnd && left; row++) left = text(row, r.start.col)
  return { top, left }
}

/** Create from Selection. Names that exist are replaced. Returns the names made. */
export function createNamesFromSelection(wb: Workbook, sheetId: string, r: RangeAddress, from: CreateNamesFrom, opts?: CmdOpts): string[] {
  const { names } = namesFromSelection(wb, sheetId, r, from)
  const made = names.filter((n) => !wb.sheets.some((s) => s.props.tables.some((t) => sameName(t.name, n.name))))
  if (!made.length) return []
  wb.transact(opts?.label ?? 'Create names', () => {
    const taken = new Set(made.map((n) => n.name.toLowerCase()))
    wb.setNames([...wb.names.filter((n) => n.scopeSheetId || !taken.has(n.name.toLowerCase())), ...made.map((n) => ({ name: n.name, formula: absoluteRef(wb, sheetId, n.range) }))])
  }, opts?.origin ?? 'user')
  return made.map((n) => n.name)
}
