/** Claude and protection: it can look, and protect or unprotect without a password. Passwords never get here. */
import type { z } from 'zod'
import * as cmd from '../commands'
import { formatRange } from '../model/address'
import { hasPassword, isFormulaHidden, PERMISSIONS, permits, protectionOf, shownFormula } from '../model/protection'
import type { Sheet } from '../model/sheet'
import { firstDataRow } from '../model/tables'
import type { TableDef } from '../model/types'
import type { Workbook } from '../model/workbook'
import { permissionName, type protectionRegistry } from './protectionSchemas'
import { need, sheetFor, target, type ToolContext, type ToolResult } from './index'

const opts = { origin: 'claude' as const }
export const HIDDEN_FORMULA = '(formula hidden by sheet protection)'
const WITH_PASSWORD = 'has a password. Only the user can remove it, with Review > Unprotect Sheet / Protect Workbook. Never ask for the password.'

export function protectionTool(ctx: ToolContext, a: z.infer<typeof protectionRegistry.protection.schema>): ToolResult {
  const wb = ctx.wb
  if (a.action === 'protect_workbook') { cmd.protectWorkbook(wb, undefined, opts); return { message: 'Protected the workbook structure' } }
  if (a.action === 'unprotect_workbook') {
    if (wb.props.protection?.structure && hasPassword(wb.props.protection)) throw new Error('The workbook protection ' + WITH_PASSWORD)
    cmd.unprotectWorkbook(wb, undefined, opts)
    return { message: 'Unprotected the workbook structure' }
  }
  const s = sheetFor(ctx, a.sheet), p = protectionOf(s)
  switch (a.action) {
    case 'status': return { sheet: s.name, ...lockInfo(s), ...(p ? { allowed: PERMISSIONS.filter(([k]) => permits(p, k)).map(([k]) => permissionName(k)) } : {}), workbookStructureProtected: !!wb.props.protection?.structure }
    case 'protect_sheet': cmd.protectSheet(wb, s.id, [...cmd.DEFAULT_PERMISSIONS, ...PERMISSIONS.filter(([k]) => a.allow?.includes(permissionName(k))).map(([k]) => k)], undefined, opts); return { message: 'Protected sheet', sheet: s.name }
    case 'unprotect_sheet':
      if (hasPassword(p)) throw new Error('The protection of this sheet ' + WITH_PASSWORD)
      cmd.unprotectSheet(wb, s.id, undefined, opts)
      return { message: 'Unprotected sheet', sheet: s.name }
    case 'add_edit_range': {
      const { s: at, r } = target(ctx, need(a.range, 'range'), a.sheet)
      cmd.setEditRanges(wb, at.id, [...(at.props.protectedRanges ?? []), { name: need(a.name, 'name'), ranges: [r] }], opts)
      return { message: 'Added edit range', sheet: at.name }
    }
    case 'remove_edit_range': {
      const list = s.props.protectedRanges ?? [], hit = list.find((x) => x.name.toLowerCase() === need(a.name, 'name').toLowerCase())
      if (!hit) throw new Error('Edit range not found.')
      if (hit.password) throw new Error('This edit range has a password. Only the user can change it.')
      cmd.setEditRanges(wb, s.id, list.filter((x) => x !== hit), opts)
      return { message: 'Removed edit range', sheet: s.name }
    }
  }
}

/** What Claude is told about a sheet's protection: whether there is a password, never anything of it. */
export function lockInfo(s: Sheet): ToolResult {
  const p = protectionOf(s)
  return {
    ...(p ? { protected: hasPassword(p) ? 'with a password' : true } : {}),
    ...(s.props.protectedRanges?.length ? { editRanges: s.props.protectedRanges.map((r) => ({ name: r.name, ranges: r.ranges.map(formatRange), ...(r.password ? { needsPassword: true } : {}) })) } : {})
  }
}

/** "=..." of a formula cell for a tool result, null for a value. */
export function formulaText(wb: Workbook, s: Sheet | undefined, row: number, col: number): string | null {
  if (s?.getCell(row, col)?.formula === undefined) return null
  const f = shownFormula(wb, s, row, col)
  return f === undefined ? HIDDEN_FORMULA : '=' + f
}

/** Tables without column formulas that sheet protection hides. */
export function shownTables(wb: Workbook, s: Sheet): TableDef[] {
  if (!protectionOf(s)) return s.props.tables
  return s.props.tables.map((t) => ({
    ...t,
    columns: t.columns.map((c, i) => {
      const col = t.range.start.col + i
      const { calculatedFormula, totalsFormula, ...rest } = c
      return {
        ...rest,
        ...(calculatedFormula !== undefined && !isFormulaHidden(wb, s, firstDataRow(t), col) ? { calculatedFormula } : {}),
        ...(totalsFormula !== undefined && !isFormulaHidden(wb, s, t.range.end.row, col) ? { totalsFormula } : {})
      }
    })
  }))
}
