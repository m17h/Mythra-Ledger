/** Review > Protect: what the commands and dialogs do. Passwords live only in dialog fields and in the calls made from them. */
import * as core from '@core/commands'
import { newPasswordCheck, passwordProof, useSpinHash } from '@core/crypto/passwords'
import { editRangesAt, hasPassword, isRefusal, MARKED_FINAL, openRange, protectionOf, rangeOpen, type Permission } from '@core/model/protection'
import type { Sheet } from '@core/model/sheet'
import type { FileSharing, PasswordCheck } from '@core/model/types'
import { docCall, resolveNow } from '../host/route'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'

/** Hash in the main process; without it (tests, a plain browser) WebCrypto does it, slowly. */
export function installPasswordHash(): void {
  const hash = window.api?.security?.hash
  if (hash) useSpinHash(hash)
}

/**
 * Cell dragging, the fill handle and menus call the document straight from event handlers. What
 * protection refuses there surfaces as an uncaught error: say it to the user.
 */
export function showRefusals(): void {
  const show = (error: unknown, event: Event): void => {
    const text = error instanceof Error ? error.message : ''
    if (!isRefusal(text)) return
    event.preventDefault()
    void useUi.getState().showMessage('Mythra Ledger', text)
  }
  window.addEventListener('error', (e) => show(e.error, e))
  window.addEventListener('unhandledrejection', (e) => show(e.reason, e))
}

const document = () => useDoc.getState().workbook
const call = async (name: string, fn: (...a: never[]) => unknown, args: unknown[]): Promise<void> => {
  await resolveNow(docCall(document(), 'cmd', name, fn as never, args))
}
const check = (password: string): Promise<PasswordCheck> | undefined => (password ? newPasswordCheck(password) : undefined)
/** The proof for an existing password; undefined when there is none to prove. */
const proofFor = async (p: { password?: PasswordCheck; passwordHash?: string }, password: string): Promise<string | undefined> => {
  const c: PasswordCheck | undefined = p.password ?? (p.passwordHash ? { legacy: p.passwordHash } : undefined)
  return c && passwordProof(c, password)
}

export const protectSheet = async (sheetId: string, allow: Permission[], password: string): Promise<void> => call('protectSheet', core.protectSheet, [sheetId, allow, await check(password)])

/** Asks for the password when there is one. */
export async function unprotectSheet(sheetId: string): Promise<void> {
  const sheet = document().getSheet(sheetId), p = protectionOf(sheet)
  if (!p) return
  if (!hasPassword(p)) return call('unprotectSheet', core.unprotectSheet, [sheetId])
  useUi.getState().openDialog({ type: 'password', title: 'Unprotect Sheet', message: `“${sheet!.name}” is protected with a password.`, submit: async (pw) => call('unprotectSheet', core.unprotectSheet, [sheetId, await proofFor(p, pw)]) })
}

export const protectWorkbook = async (password: string): Promise<void> => call('protectWorkbook', core.protectWorkbook, [await check(password)])

export async function unprotectWorkbook(): Promise<void> {
  const p = document().props.protection
  if (!p?.structure) return
  if (!hasPassword(p)) return call('unprotectWorkbook', core.unprotectWorkbook, [])
  useUi.getState().openDialog({ type: 'password', title: 'Unprotect Workbook', message: 'The structure of this workbook is protected with a password.', submit: async (pw) => call('unprotectWorkbook', core.unprotectWorkbook, [await proofFor(p, pw)]) })
}

export const setEditRanges = (sheetId: string, list: core.EditRangeInput[]): Promise<void> => call('setEditRanges', core.setEditRanges, [sheetId, list])

/** `password`: undefined keeps the one there is, '' takes it away. */
export async function setSaveOptions(readOnlyRecommended: boolean, password: string | undefined): Promise<void> {
  const old = document().props.fileSharing
  const next: FileSharing = { ...old, readOnlyRecommended: readOnlyRecommended || undefined, password: password === undefined ? old?.password : await check(password) }
  await call('setFileSharing', core.setFileSharing, [next])
}

export async function toggleFinal(): Promise<void> {
  const final = !document().props.final
  if (final) {
    const b = await useUi.getState().showMessage('Mark as Final', 'The workbook is marked as final to say that editing is done: typing and commands are switched off until someone chooses Edit Anyway. This is not a security feature. The mark is kept when you save.', ['Mark as Final', 'Cancel'])
    if (b !== 'Mark as Final') return
  }
  await call('setFinal', core.setFinal, [final])
}

/**
 * The cell is locked, but lies in an edit range with a password: ask for it, then go on. False when
 * no range covers the cell.
 */
export function askRangePassword(sheet: Sheet, row: number, col: number, then: () => void): boolean {
  const wb = document(), closed = editRangesAt(sheet, row, col).filter((r) => !rangeOpen(wb, sheet.id, r))
  if (!closed.length || !protectionOf(sheet)) return false
  const range = closed[0]
  useUi.getState().openDialog({
    type: 'password', title: 'Unlock Range', message: 'The cell you are trying to change is password protected. Enter the password to change this cell.',
    submit: async (pw) => {
      const proof = await proofFor(range, pw)
      await call('unlockEditRange', core.unlockEditRange, [sheet.id, range.id, proof ?? ''])
      // The document knows now; so must this copy of it (background document).
      openRange(document(), sheet.id, range)
      setTimeout(then, 0)
    }
  })
  return true
}

/** A document marked as final takes no change; true when that was said. */
export function blockIfFinal(): boolean {
  if (!document().props.final) return false
  void useUi.getState().showMessage('Mythra Ledger', MARKED_FINAL)
  return true
}
