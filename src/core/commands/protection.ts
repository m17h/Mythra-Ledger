/**
 * Turning protection on and off. A password never gets here: callers pass a `PasswordCheck` for a new one
 * and a proof (crypto/passwords.ts `passwordProof`) for an existing one. What protection then refuses is
 * decided in model/protection.ts. Steps with a password cannot be undone, nor can what came before.
 */
import { proves, WRONG_PASSWORD } from '../crypto/passwords'
import { assertUnprotected, hasPassword, NEEDS_PASSWORD, openRange, PERMISSIONS, protectionOf, rangeOpen, type Permission } from '../model/protection'
import type { FileSharing, PasswordCheck, ProtectedRange, SheetProtection } from '../model/types'
import { newId, type Workbook } from '../model/workbook'
import type { CmdOpts } from './index'

export { editRangesAt, isCellLocked, isFormulaHidden, permits, PERMISSIONS, protectionOf } from '../model/protection'

const origin = (o?: CmdOpts) => o?.origin ?? 'user'

/** Throws unless there is no password, or `proof` is right. */
function checkPassword(p: { password?: PasswordCheck; passwordHash?: string }, proof: string | undefined): void {
  const check: PasswordCheck | undefined = p.password ?? (p.passwordHash ? { legacy: p.passwordHash } : undefined)
  if (!check || proves(check, proof)) return
  throw new Error(proof === undefined ? NEEDS_PASSWORD : WRONG_PASSWORD)
}

/** Excel's dialog starts with selecting allowed and everything else not. */
export const DEFAULT_PERMISSIONS: readonly Permission[] = ['allowSelectLockedCells', 'allowSelectUnlockedCells']

const SELECTING: ReadonlySet<Permission> = new Set(DEFAULT_PERMISSIONS)

export function protectSheet(wb: Workbook, sheetId: string, allow: readonly Permission[] = DEFAULT_PERMISSIONS, password?: PasswordCheck, opts?: CmdOpts): void {
  const sheet = wb.getSheet(sheetId)
  if (!sheet) throw new Error('That sheet no longer exists.')
  if (protectionOf(sheet)) throw new Error(`The sheet “${sheet.name}” is already protected.`)
  const next: SheetProtection = { enabled: true, ...(password ? { password } : {}) }
  // Selecting is allowed unless switched off; locked cells cannot be selected without unlocked ones.
  for (const [k] of PERMISSIONS) if (allow.includes(k) && !SELECTING.has(k)) next[k] = true
  if (!allow.includes('allowSelectUnlockedCells')) next.allowSelectUnlockedCells = next.allowSelectLockedCells = false
  else if (!allow.includes('allowSelectLockedCells')) next.allowSelectLockedCells = false
  wb.transact(opts?.label ?? 'Protect sheet', () => {
    wb.setSheetProp(sheetId, 'protection', next)
    if (password) wb.sealHistory()
  }, origin(opts))
}

export function unprotectSheet(wb: Workbook, sheetId: string, proof?: string, opts?: CmdOpts): void {
  const p = protectionOf(wb.getSheet(sheetId))
  if (!p) return
  checkPassword(p, proof)
  wb.transact(opts?.label ?? 'Unprotect sheet', () => {
    wb.unguarded(() => wb.setSheetProp(sheetId, 'protection', undefined))
    if (hasPassword(p)) wb.sealHistory()
  }, origin(opts))
}

/** Protect the structure (`password` undefined: without one). */
export function protectWorkbook(wb: Workbook, password?: PasswordCheck, opts?: CmdOpts): void {
  if (wb.props.protection?.structure) throw new Error('The workbook is already protected.')
  const { password: _old, ...rest } = wb.props.protection ?? { structure: false }
  wb.transact(opts?.label ?? 'Protect workbook', () => {
    wb.setWorkbookProps({ ...wb.props, protection: { ...rest, structure: true, ...(password ? { password } : {}) } })
    if (password) wb.sealHistory()
  }, origin(opts))
}

export function unprotectWorkbook(wb: Workbook, proof?: string, opts?: CmdOpts): void {
  const p = wb.props.protection
  if (!p?.structure) return
  checkPassword(p, proof)
  wb.transact(opts?.label ?? 'Unprotect workbook', () => {
    wb.unguarded(() => wb.setWorkbookProps({ ...wb.props, protection: undefined }))
    if (hasPassword(p)) wb.sealHistory()
  }, origin(opts))
}

export interface EditRangeInput extends Omit<ProtectedRange, 'id'> { id?: string }

/** Review > Allow Edit Ranges: the whole list. Only while the sheet is not protected, as in Excel. */
export function setEditRanges(wb: Workbook, sheetId: string, list: EditRangeInput[], opts?: CmdOpts): void {
  assertUnprotected(wb, sheetId)
  const seen = new Set<string>()
  const next = list.map((r): ProtectedRange => {
    const name = r.name.trim()
    if (!/^[\p{L}_][\p{L}\p{N}_.]*$/u.test(name) || name.length > 255) throw new Error(`“${r.name}” is not a valid title. Use letters, numbers and underscores, starting with a letter.`)
    if (seen.has(name.toLowerCase())) throw new Error(`There are two ranges with the title “${name}”.`)
    seen.add(name.toLowerCase())
    if (!r.ranges.length) throw new Error(`Say which cells “${name}” refers to.`)
    return { ...r, id: r.id ?? newId('range'), name, ranges: r.ranges }
  })
  wb.transact(opts?.label ?? 'Allow edit ranges', () => wb.setSheetProp(sheetId, 'protectedRanges', next.length ? next : undefined), origin(opts))
}

/** Open an edit range for this session. */
export function unlockEditRange(wb: Workbook, sheetId: string, id: string, proof: string): void {
  const r = wb.getSheet(sheetId)?.props.protectedRanges?.find((x) => x.id === id)
  if (!r || rangeOpen(wb, sheetId, r)) return
  if (!r.password || !proves(r.password, proof)) throw new Error(WRONG_PASSWORD)
  openRange(wb, sheetId, r)
}

/** Password to modify and "read-only recommended"; `undefined` removes both. */
export function setFileSharing(wb: Workbook, sharing: FileSharing | undefined, opts?: CmdOpts): void {
  const next = sharing && (sharing.password || sharing.readOnlyRecommended) ? sharing : undefined
  if (JSON.stringify(next) === JSON.stringify(wb.props.fileSharing)) return
  wb.transact(opts?.label ?? 'Save options', () => wb.setWorkbookProps({ ...wb.props, fileSharing: next }), origin(opts))
}

export function setFinal(wb: Workbook, final: boolean, opts?: CmdOpts): void {
  if (!!wb.props.final === final) return
  wb.transact(opts?.label ?? (final ? 'Mark as final' : 'Edit anyway'), () => wb.setWorkbookProps({ ...wb.props, final: final || undefined }), origin(opts))
}
