import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { Workbook } from '@core/model/workbook'
import * as cmd from '@core/commands'
import { exportXlsx } from '@core/io/xlsx'
import { useDoc } from '../state/doc'
import { autoSaveDecision, backoffAfter, clearRecoveryCopy, loadRecovered, recoveredName, recoveryIdle, saveRecoveryNow, setRecoveryBridgeForTest, type RecoveryBridge } from './autorecover'

let calls: string[] = []
let saveGate: Promise<void> | null = null
let failSave = false
let stored: Uint8Array | null = null
const bridge: RecoveryBridge = {
  save: async () => { calls.push('save'); if (saveGate) await saveGate; if (failSave) throw new Error('disk full'); return { savedAt: 1 } },
  clear: async () => { calls.push('clear') },
  read: async () => ({ info: { path: 'C:\\Docs\\Budget.xlsx', title: 'Budget.xlsx' }, bytes: stored! }),
  adopt: async (id) => { calls.push('adopt:' + id) }
}
beforeEach(() => { calls = []; saveGate = null; failSave = false; setRecoveryBridgeForTest(bridge) })
afterEach(() => setRecoveryBridgeForTest(null))

const dirty = () => useDoc.getState().dirty
const edit = (wb: Workbook, text: string) => cmd.setCellInput(wb, wb.sheets[0].id, 0, 0, text)

describe('recovered workbooks (review fixes)', () => {
  it('stay unsaved, even after undoing every edit, until a real save', () => {
    const wb = new Workbook()
    useDoc.getState().setWorkbook(wb, null, { unsaved: true })
    expect(dirty()).toBe(true)
    edit(wb, '1')
    wb.undo()
    expect(dirty()).toBe(true)
    useDoc.getState().markSaved('C:\\Docs\\Budget.xlsx')
    expect(dirty()).toBe(false)
    edit(wb, '2'); wb.undo()
    expect(dirty()).toBe(false)
    // Ordinary documents are unaffected.
    useDoc.getState().setWorkbook(new Workbook())
    expect(dirty()).toBe(false)
  })
  it('take over their recovery entry instead of deleting it, and only after the copy opened', async () => {
    const src = new Workbook()
    edit(src, 'recovered')
    stored = await exportXlsx(src)
    await loadRecovered('old-1-1')
    expect(calls).toEqual(['adopt:old-1-1'])
    expect(dirty()).toBe(true)
    expect(useDoc.getState().workbook.sheets[0].getValue(0, 0)).toBe('recovered')
    expect(recoveredName(useDoc.getState().workbook)).toBe('Budget (Recovered)')
    // A damaged copy is never adopted (so it stays recoverable).
    calls = []
    stored = new Uint8Array([1, 2, 3])
    await expect(loadRecovered('bad-1-1')).rejects.toThrow()
    expect(calls).toEqual([])
  })
})

describe('AutoRecover saves (review fixes)', () => {
  it('reports a failed copy instead of swallowing it', async () => {
    const wb = new Workbook()
    useDoc.getState().setWorkbook(wb)
    edit(wb, 'x')
    failSave = true
    await expect(saveRecoveryNow()).rejects.toThrow(/disk full/)
  })
  it('removes a copy whose save finished after the document became clean', async () => {
    const wb = new Workbook()
    useDoc.getState().setWorkbook(wb)
    edit(wb, 'x')
    let release!: () => void
    saveGate = new Promise((r) => { release = r })
    const saving = saveRecoveryNow()
    for (let i = 0; i < 50 && !calls.includes('save'); i++) await new Promise((r) => setTimeout(r, 5))
    expect(calls).toEqual(['save'])
    useDoc.getState().markSaved('C:\\Docs\\Book.xlsx')
    const clearing = clearRecoveryCopy()
    release()
    await saving; await clearing; await recoveryIdle()
    expect(calls).toEqual(['save', 'clear'])
  })
  it('serialises clear after a pending save (clear never overtakes it)', async () => {
    const wb = new Workbook()
    useDoc.getState().setWorkbook(wb)
    edit(wb, 'y')
    let release!: () => void
    saveGate = new Promise((r) => { release = r })
    const saving = saveRecoveryNow()
    const clearing = clearRecoveryCopy()
    setTimeout(release, 20)
    await Promise.all([saving, clearing])
    expect(calls).toEqual(['save', 'clear'])
  })
  it('waits while the user is editing or typing, and backs off after slow exports', () => {
    const base = { enabled: true, dirty: true, changedSinceCopy: true, editing: false, now: 1_000_000, lastSavedAt: 0, intervalMs: 120_000, lastInputAt: 0, backoffUntil: 0 }
    expect(autoSaveDecision(base)).toBe('save')
    expect(autoSaveDecision({ ...base, editing: true })).toBe('wait')
    expect(autoSaveDecision({ ...base, lastInputAt: base.now - 500 })).toBe('wait')
    expect(autoSaveDecision({ ...base, lastSavedAt: base.now - 60_000 })).toBe('wait')
    expect(autoSaveDecision({ ...base, backoffUntil: base.now + 1 })).toBe('wait')
    expect(autoSaveDecision({ ...base, dirty: false })).toBe('wait')
    expect(autoSaveDecision({ ...base, changedSinceCopy: false })).toBe('wait')
    expect(backoffAfter(100, 120_000)).toBe(120_000)
    expect(backoffAfter(30_000, 120_000)).toBe(900_000)
  })
})
