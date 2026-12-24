/** Protection as the menus, shortcuts and dialogs meet it. Also runs with the document host on. */
import { afterAll, beforeAll, beforeEach, describe, expect, it, vi } from 'vitest'
import * as core from '@core/commands'
import { spinHash } from '../../../main/crypto/spin'
import { useSpinHash, WRONG_PASSWORD } from '@core/crypto/passwords'
import { MARKED_FINAL, PROTECTED_CELL, type Permission } from '@core/model/protection'
import { parseRange } from '@core/model/address'
import { Workbook } from '@core/model/workbook'
import { registerActions } from '../commands/actions'
import { registerFeatureActions } from '../commands/featureActions'
import { registerObjectActions } from '../objects/objectActions'
import { registerCommentActions } from '../comments/actions'
import { registerAnalysisActions } from '../analysis/analysisActions'
import { registerSlicerActions } from '../slicers/slicerActions'
import { registerTableActions } from '../tables/tableActions'
import { registerAuditActions } from '../audit/auditActions'
import { registerWhatIfActions } from '../whatif/whatifActions'
import { registerDataActions } from '../data/dataActions'
import { NEEDS } from './guard'
import { allCommands, getCommand, isEnabled, run, setErrorReporter } from '../commands/registry'
import { moveActive, moveAfterCommit, selectCell } from '../commands/nav'
import { beginEdit } from '../editing/session'
import { registerAutomateActions } from '../automate/automateActions'
import { askReadOnly, isReadOnly } from '../files/readOnly'
import { hostFor } from '../host/current'
import { useDoc } from '../state/doc'
import { useUi, type DialogState } from '../state/ui'
import { protectSheet, protectWorkbook, setEditRanges, setSaveOptions, unprotectSheet } from './actions'
import { registerProtectionActions } from './protectionActions'

vi.stubGlobal('document', { querySelector: () => null })
const said: string[] = []
beforeAll(() => {
  registerActions(); registerFeatureActions(); registerProtectionActions()
  registerObjectActions(); registerCommentActions(); registerAnalysisActions(); registerTableActions(); registerSlicerActions(); registerAuditActions(); registerWhatIfActions(); registerDataActions(); registerAutomateActions()
  setErrorReporter((_id, m) => said.push(m))
  useSpinHash(spinHash)
})
afterAll(() => useSpinHash(null))

const doc = () => useDoc.getState(), book = () => doc().workbook, sheet = () => book().getSheet(doc().activeSheetId)!
const settle = async () => { await hostFor(book())?.barrier() }
const all = (...allow: Permission[]): Permission[] => [...core.DEFAULT_PERMISSIONS, ...allow]
const dialog = () => useUi.getState().dialog as Extract<DialogState, { type: 'password' }>
const at = () => { const a = doc().selection.active; return [a.row, a.col] }

/** A1:C3 filled; B2 and C3 unlocked. */
beforeEach(async () => {
  said.length = 0
  useUi.setState({ editing: null, dialog: null, clip: null })
  const wb = new Workbook(), id = wb.sheets[0].id
  core.setRangeInputs(wb, id, { row: 0, col: 0 }, [[1, 2, 3], [4, 5, 6], [7, 8, 9]])
  for (const r of ['B2', 'C3']) core.formatRange(wb, id, parseRange(r)!, { protection: { locked: false } })
  doc().setWorkbook(wb)
  await settle()
})

describe('commands on a protected sheet', () => {
  it('are all known by name', () => {
    const ids = allCommands().map((c) => c.id), groups = new Set(ids.map((id) => id.split('.')[0]))
    expect(Object.keys(NEEDS).filter((k) => (k.includes('.') ? !getCommand(k) : !groups.has(k)))).toEqual([])
    expect([...groups].filter((g) => !(g in NEEDS))).toEqual([])
  })

  it('are greyed out unless the protection allows them, and shortcuts say why', async () => {
    const ids = ['format.bold', 'insert.rowsAbove', 'delete.rows', 'data.sortAsc', 'insert.chart', 'format.merge', 'insert.sheet']
    for (const id of ids) expect(getCommand(id), id).toBeDefined()
    await protectSheet(doc().activeSheetId, all('allowInsertRows'), '')
    expect(ids.filter(isEnabled)).toEqual(['insert.rowsAbove', 'insert.sheet'])
    expect(run('format.bold')).toBe(false)
    expect(said).toEqual([PROTECTED_CELL])
    expect(isEnabled('sheet.protect')).toBe(true)
    await unprotectSheet(doc().activeSheetId)
    expect(isEnabled('format.bold')).toBe(true)
  })

  it('follow the structure and the final mark', async () => {
    await protectWorkbook('')
    for (const id of ['insert.sheet', 'delete.sheet', 'sheet.rename', 'sheet.hide']) expect(isEnabled(id), id).toBe(false)
    expect(isEnabled('format.bold')).toBe(true)
    core.setFinal(book(), true, { origin: 'import' })
    if (hostFor(book())) return // set on the replica only: enough for the check above
    expect(isEnabled('format.bold')).toBe(false)
    expect(beginEdit()).toBe(false)
    expect(useUi.getState().dialog).toMatchObject({ type: 'message', message: MARKED_FINAL })
  })
})

describe('passwords', () => {
  it('unprotect only when right, and leave nothing to undo', async () => {
    const id = doc().activeSheetId
    await protectSheet(id, all(), 'test-pass')
    expect(sheet().props.protection?.password).toMatchObject({ algorithm: 'SHA-512', spin: 100000 })
    expect(JSON.stringify(sheet().props)).not.toContain('test-pass')
    expect(book().canUndo).toBe(false)
    await unprotectSheet(id)
    expect(dialog()).toMatchObject({ type: 'password', title: 'Unprotect Sheet' })
    await expect(dialog().submit('wrong')).rejects.toThrow(WRONG_PASSWORD)
    expect(sheet().props.protection?.enabled).toBe(true)
    await dialog().submit('test-pass')
    expect(sheet().props.protection).toBeUndefined()
  })

  it('open an edit range for the session', async () => {
    const id = doc().activeSheetId
    const { newPasswordCheck } = await import('@core/crypto/passwords')
    await setEditRanges(id, [{ name: 'Inputs', ranges: [parseRange('A1:A2')!], password: await newPasswordCheck('test-pass') }])
    await protectSheet(id, all(), '')
    selectCell({ row: 0, col: 0 }, false)
    expect(beginEdit()).toBe(false)
    expect(dialog()).toMatchObject({ type: 'password', title: 'Unlock Range' })
    await expect(dialog().submit('nope')).rejects.toThrow(WRONG_PASSWORD)
    await dialog().submit('test-pass')
    useUi.setState({ dialog: null })
    await new Promise((r) => setTimeout(r, 5))
    expect(useUi.getState().editing).toMatchObject({ row: 0, col: 0 })
  })

  it('to modify: the right one gives write access, otherwise the workbook is read-only', async () => {
    await setSaveOptions(false, 'test-pass')
    await settle()
    const ask = askReadOnly(book(), 'Book.xlsx')
    await expect(dialog().submit('nope')).rejects.toThrow(WRONG_PASSWORD)
    await dialog().submit('test-pass')
    await ask
    expect(isReadOnly(book())).toBe(false)
    const again = askReadOnly(book(), 'Book.xlsx')
    dialog().onCancel!()
    await again
    expect(isReadOnly(book())).toBe(true)
  })
})

describe('selection', () => {
  it('Tab goes through the unlocked cells', async () => {
    await protectSheet(doc().activeSheetId, all(), '')
    selectCell({ row: 0, col: 0 }, false)
    const seen = []
    for (let i = 0; i < 3; i++) { moveAfterCommit('right'); seen.push(at()) }
    expect(seen).toEqual([[1, 1], [2, 2], [1, 1]])
    moveAfterCommit('left')
    expect(at()).toEqual([2, 2])
  })

  it('passes over cells that may not be selected', async () => {
    selectCell({ row: 1, col: 1 }, false)
    await protectSheet(doc().activeSheetId, ['allowSelectUnlockedCells'], '')
    selectCell({ row: 0, col: 0 }, false)
    expect(at()).toEqual([1, 1])
    moveActive(0, 1)
    expect(at()).toEqual([1, 1])
  })
})
