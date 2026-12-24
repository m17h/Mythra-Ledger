/** Version history in the window, over the real store of main. Also runs with the document host on. */
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import * as core from '@core/commands'
import { createEngine } from '@core/engine'
import { exportXlsx, importXlsx } from '@core/io/xlsx'
import { Workbook } from '@core/model/workbook'
import { decryptPackage, DecryptError, encryptPackage, isEncryptedFile } from '../../../main/crypto/office'
import { DocumentLocks } from '../../../main/locks'
import { VersionStore } from '../../../main/versions/store'
import { DEFAULT_LIMITS, readSummary, type VersionInfo } from '../../../shared/versions'
import { isEncrypted, lockArg, setLock } from '../files/lock'
import { isReadOnly, openReadOnly } from '../files/readOnly'
import { cmd } from '../host/cmd'
import { hostFor } from '../host/current'
import { openInHost } from '../host/session'
import { journalNeedsSnapshot, setRecoveryBridgeForTest, type RecoveryBridge } from '../recovery/autorecover'
import { useDoc } from '../state/doc'
import { useUi, type DialogState } from '../state/ui'
import { DocClient } from '../host/client'
import { portTransport } from '../host/views'
import { useViews } from '../windows/state'
import { endViews, serve } from '../windows/windows'
import { regionOf, setUserRegion, US } from '@core/locale/region'
import { askRestore, compareWithNow, compareWithOlder, keepNow, loadVersions, openPending, restoreVersion, summarise, summaryText, takeCells, takeSheet, useVersions, closeBeside } from './versions'

const seal = async (bytes: Uint8Array, password: string): Promise<Uint8Array> => { const out: Uint8Array[] = []; for await (const c of encryptPackage([bytes], password)) out.push(c); return new Uint8Array(Buffer.concat(out)) }
type Cells = Record<string, Record<string, string>>
async function book(sheets: Cells): Promise<Uint8Array> {
  const wb = new Workbook()
  createEngine(wb)
  Object.entries(sheets).forEach(([name, cells], i) => {
    if (i) core.addSheet(wb, name); else core.renameSheet(wb, wb.sheets[0].id, name)
    const s = wb.getSheetByName(name)!
    for (const [a, v] of Object.entries(cells)) core.setCellInput(wb, s.id, Number(a.slice(1)) - 1, a.charCodeAt(0) - 65, v)
  })
  return exportXlsx(wb)
}

let dir: string, file: string, store: VersionStore, locks: DocumentLocks, pending: { bytes: Uint8Array; info: VersionInfo; title: string } | null, closed: number, failAdd: boolean
const doc = () => useDoc.getState(), wb = () => doc().workbook
/** What one would type for this cell. */
const text = (w: Workbook, sheet: string, row: number, col: number) => { const c = w.getSheetByName(sheet)?.getCell(row, col); return c?.formula ? `=${c.formula}` : c?.value ?? null }
const input = (sheet: string, row: number, col: number) => text(wb(), sheet, row, col)
const undo = async (): Promise<void> => { wb().undo(); await hostFor(wb())?.query('docInfo').catch(() => {}) }
const until = async (ok: () => unknown) => { for (let i = 0; !ok() && i < 1000; i++) await new Promise((r) => setTimeout(r, 5)); expect(ok()).toBeTruthy() }
const dialog = async <T extends DialogState['type']>(type: T) => { await until(() => useUi.getState().dialog?.type === type); return useUi.getState().dialog as Extract<DialogState, { type: T }> }
const answer = async (button: string) => { const d = await dialog('message'); useUi.getState().closeDialog(); d.onResult?.(button) }
const versions = async () => (await loadVersions())!.versions

/** Open the file as the window does. */
async function show(bytes: Uint8Array, password?: string): Promise<void> {
  if (hostFor(wb())) await openInHost('xlsx', bytes, { name: 'Budget.xlsx', filePath: file })
  else doc().setWorkbook(await importXlsx(bytes), file)
  if (password) setLock(wb(), locks.create(1, password))
  doc().markSaved(file)
}
/** A save of these contents, as far as the store is told. */
async function saved(bytes: Uint8Array): Promise<void> { await writeFile(file, bytes); store.saved(file); await store.idle() }

beforeEach(async () => {
  dir = await mkdtemp(join(tmpdir(), 'cellar-versions-ui-')); file = join(dir, 'Budget.xlsx')
  store = new VersionStore(join(dir, 'Versions')); locks = new DocumentLocks(); pending = null; closed = 0; failAdd = false
  const password = (lock?: string) => locks.password(1, lock)
  vi.stubGlobal('window', Object.assign(new EventTarget(), {
    api: {
      app: { close: () => { closed++ }, setTitle: () => {} },
      security: {
        decrypt: async (bytes: Uint8Array, pw: string) => { try { return { bytes: await decryptPackage(bytes, pw), journal: '', lock: locks.create(1, pw) } } catch (e) { if (e instanceof DecryptError) return { failure: e.reason, message: e.message }; throw e } },
        lock: async (p: string) => locks.create(1, p), setCurrent: () => {}, release: (id: string) => locks.release(1, id)
      },
      versions: {
        list: (p: string) => store.list(p),
        read: async (p: string, id: string, lock?: string) => { const r = await store.read(p, id), pw = password(lock); if (r.info.encrypted && pw) try { return { ...r, bytes: await decryptPackage(r.bytes, pw) } } catch { /* another password */ } return r },
        add: async (p: string, bytes: Uint8Array | null, o: object, lock?: string) => { if (failAdd) throw new Error('The disk is full.'); if (!bytes) return store.addFile(p, o); const pw = password(lock); return store.add(p, [pw ? await seal(bytes, pw) : bytes], o) },
        update: (p: string, id: string, c: object) => store.update(p, id, c), remove: (p: string, ids: string[]) => store.remove(p, ids), setOff: (p: string, off: boolean) => store.setOff(p, off),
        limits: () => store.limits(), setLimits: (l: unknown) => store.setLimits(l), usage: () => store.usage(), removeAll: () => store.removeAll(),
        open: async () => {}, pending: async () => { const p = pending; pending = null; return p }
      }
    }
  }))
  useUi.setState({ dialog: null, status: null })
  doc().setWorkbook(new Workbook())
})
afterEach(async () => { closeBeside(); setRecoveryBridgeForTest(null); useUi.setState({ dialog: null }); await store.idle(); vi.unstubAllGlobals(); await rm(dir, { recursive: true, force: true }) })

/** Two saves; the window shows the second. */
async function two(): Promise<VersionInfo[]> {
  const a = await book({ Plan: { A1: 'one', B1: '10', B2: '=B1*2' }, Notes: { A1: 'keep' } }), b = await book({ Plan: { A1: 'two', B1: '10', B2: '=B1*3' }, Extra: { A1: 'x' } })
  await saved(a); await saved(b)
  await show(b)
  return versions()
}

describe('version history in the window', { timeout: 60_000 }, () => {
  it('has no versions of a workbook without a file, and says why none can be kept', async () => {
    expect(await loadVersions()).toBeNull()
    await expect(keepNow('x')).rejects.toThrow(/Save this workbook first/)
  })
  it('says what changed in each version, and remembers it', async () => {
    const list = await two()
    expect(list).toHaveLength(2)
    await summarise(() => true)
    const s = useVersions.getState().list!.versions.map((v) => summaryText(v.summary!))
    expect(s[0]).toMatch(/^\d cells changed: Plan, Notes removed, Extra added$|^\d cells changed: Plan, Extra added, Notes removed$/)
    expect(s[1]).toBe('The oldest version')
    expect((await versions()).every((v) => v.summary)).toBe(true)
  })
  it('compares with the workbook now, also what is not saved, and with the version before', async () => {
    const [newer, older] = await two()
    await cmd.setCellInput(wb(), wb().getSheetByName('Plan')!.id, 4, 0, 'typed')
    const r = (await compareWithNow(older))!
    expect(r.sheets).toEqual(['Plan', 'Notes'])
    const plan = r.diff.sheets.find((s) => s.name === 'Plan')!
    expect(plan.changes.map((c) => [c.row, c.col, c.was, c.now])).toEqual([[0, 0, 'one', 'two'], [1, 1, '=B1*2', '=B1*3'], [4, 0, undefined, 'typed']])
    expect(r.diff.sheets.map((s) => [s.name, s.change])).toEqual(expect.arrayContaining([['Notes', 'removed'], ['Extra', 'added']]))
    expect((await compareWithOlder(newer, older))!.sheets.find((s) => s.name === 'Plan')!.cells).toBe(2)
  })
  it('shows an inserted row as one, and takes back a cell that has moved since', async () => {
    const [, older] = await two()
    const more = await book({ Plan: { A1: 'one', B1: '10', B2: '=B1*2' }, Notes: { A1: 'keep' } })
    await show(more)
    cmd.insertRows(wb(), wb().getSheetByName('Plan')!.id, 0, 2)
    cmd.setCellInput(wb(), wb().getSheetByName('Plan')!.id, 0, 0, 'Title')
    cmd.setCellInput(wb(), wb().getSheetByName('Plan')!.id, 3, 1, '=B3*4')
    const [plan] = (await compareWithNow(older))!.diff.sheets
    expect(plan).toMatchObject({ cells: 1, inserted: { rows: 2, cols: 0 }, lines: [{ axis: 'row', change: 'inserted', at: 0, count: 2, text: 'Title' }], changes: [{ row: 3, col: 1, was: '=B3*2', now: '=B3*4', from: { row: 1, col: 1 } }] })
    expect(await takeCells(older, [{ sheet: 'Plan', cells: plan.changes }])).toBe(true)
    await until(() => input('Plan', 3, 1) === '=B3*2')
    expect((await compareWithNow(older))!.diff).toMatchObject({ cells: 0, sheets: [{ name: 'Plan' }] })
  })
  it('says it in short', () => {
    const s = { against: 'x', cells: 0, sheets: [{ name: 'Plan', change: 'changed' as const, cells: 0 }] }
    expect(summaryText({ ...s, inserted: { rows: 1, cols: 0 }, deleted: { rows: 0, cols: 2 }, other: 1 })).toBe('1 row inserted, 2 columns deleted, 1 other change: Plan')
    expect(summaryText({ ...s, cells: 3 })).toBe('3 cells changed: Plan')
    expect(summaryText({ ...s, sheets: [], other: 2 })).toBe('2 other changes')
    expect(summaryText({ ...s, sheets: [] })).toBe('No changes')
    // From an earlier version of the app, or not to be trusted.
    expect(readSummary({ ...s, inserted: { rows: -1, cols: 0 }, deleted: 'x', other: 1.5 })).toEqual(s)
    expect(readSummary({ ...s, inserted: { rows: 2, cols: 0, more: 1 }, other: 4 })).toEqual({ ...s, inserted: { rows: 2, cols: 0 }, other: 4 })
  })
  it('with several windows on the workbook, acts on its document: all of them show what is taken back', async () => {
    const [, older] = await two(), { port1, port2 } = new MessageChannel(), gone: string[] = [], errors: string[] = []
    const context = () => ({ sheetId: client.view.sheets[0]?.id ?? '', selection: { active: { row: 0, col: 0 }, ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }] } })
    const client: DocClient = new DocClient(portTransport(Promise.resolve(port2)), { reset() {}, changed() {}, status() {}, error: (m) => errors.push(m), fatal: (r) => gone.push(r), context }, 'x', { attach: new Map() })
    const theirs = (row: number, col: number) => text(client.view, 'Plan', row, col), asked = vi.fn(async () => true)
    Object.assign(window.api, { views: { finishOthers: asked, closeOthers: () => {} } })
    useViews.setState({ count: 2 })
    const off = doc().workbook, stop = useDoc.subscribe((s) => { if (s.workbook !== off) endViews() })
    try {
      serve(7, port1)
      await client.ready
      client.setViewport(client.view.sheets[0].id, 0, 40, 0, 10)
      await until(() => client.viewportReady)
      // Typed in the other window: part of what is compared.
      cmd.setCellInput(client.view, client.view.sheets[0].id, 4, 0, 'typed there')
      await client.barrier()
      const plan = (await compareWithNow(older))!.diff.sheets.find((s) => s.name === 'Plan')!
      expect(plan.changes.map((c) => c.now)).toEqual(['two', '=B1*3', 'typed there'])
      await takeCells(older, [{ sheet: 'Plan', cells: [{ row: 0, col: 0 }, { row: 1, col: 1 }] }])
      await until(() => theirs(0, 0) === 'one' && theirs(1, 1) === '=B1*2')
      client.view.undo()
      await until(() => input('Plan', 0, 0) === 'two' && theirs(0, 0) === 'two')
      await takeSheet(older, 'Notes')
      await until(() => !!client.view.getSheetByName('Notes'))
      // A window that cannot finish its cell: nothing is restored.
      asked.mockResolvedValueOnce(false)
      const before = wb()
      await expect(restoreVersion(older)).rejects.toThrow(/Another window/)
      expect(wb()).toBe(before)
      const answered = askRestore(older)
      expect(JSON.stringify(await dialog('message'))).toContain('The other windows of this workbook will close.')
      await answer('Restore')
      expect(await answered).toBe(true)
      expect([input('Plan', 0, 0), input('Plan', 4, 0)]).toEqual(['one', null])
      await until(() => gone.length > 0)
      // What the other window typed is in the version kept before.
      const kept = (await versions())[0]
      expect((await compareWithNow(kept))!.diff.sheets.find((s) => s.name === 'Plan')!.changes.map((c) => c.was)).toContain('typed there')
      expect(errors).toEqual([])
    } finally { stop(); useViews.setState({ count: 1 }); port2.close() }
  })
  it('shows formulas and numbers as the user writes them, and gives them to Claude in the US form', async () => {
    const [, older] = await two()
    await cmd.setCellInput(wb(), wb().getSheetByName('Plan')!.id, 1, 1, '=SUM(B1,1.5)')
    setUserRegion(regionOf('de-DE'))
    try {
      const now = async (plain?: boolean) => (await compareWithNow(older, 10, plain))!.diff.sheets.find((s) => s.name === 'Plan')!.changes.find((c) => c.row === 1)!.now
      expect([await now(), await now(true)]).toEqual(['=SUM(B1;1,5)', '=SUM(B1,1.5)'])
    } finally { setUserRegion(US) }
  })
  it('takes cells and a sheet back, each undone in one step', async () => {
    const [, older] = await two()
    expect(await takeCells(older, [{ sheet: 'Plan', cells: [{ row: 0, col: 0 }, { row: 1, col: 1 }] }])).toBe(true)
    expect([input('Plan', 0, 0), input('Plan', 1, 1), wb().getSheetByName('Plan')!.getValue(1, 1)]).toEqual(['one', '=B1*2', 20])
    await undo()
    expect([input('Plan', 0, 0), input('Plan', 1, 1)]).toEqual(['two', '=B1*3'])
    expect(await takeSheet(older, 'Notes')).toBe(true)
    expect(input('Notes', 0, 0)).toBe('keep')
    await undo()
    expect(wb().getSheetByName('Notes')).toBeUndefined()
    // In place of the one that is there.
    expect(await takeSheet(older, 'Plan')).toBe(true)
    expect(input('Plan', 0, 0)).toBe('one')
    expect(wb().sheets.map((s) => s.name)).toEqual(['Plan', 'Extra'])
  })
  it('restores the whole workbook: what was there is kept first, and the file waits for the user to save', async () => {
    const [, older] = await two()
    await cmd.setCellInput(wb(), wb().getSheetByName('Plan')!.id, 4, 0, 'not saved')
    const onDisk = await readFile(file), bridge: RecoveryBridge = { save: async () => ({ savedAt: 1 }), clear: async () => {}, read: async () => { throw new Error('none') }, adopt: async () => {}, journal: async () => ({ savedAt: 1 }) }
    setRecoveryBridgeForTest(bridge)
    expect(await restoreVersion(older)).toBe(true)
    expect([wb().sheets.map((s) => s.name), input('Plan', 0, 0), doc().dirty, doc().filePath]).toEqual([['Plan', 'Notes'], 'one', true, file])
    // Its recovery copy cannot build on the file, which has other contents.
    expect(journalNeedsSnapshot()).toBe(true)
    expect((await readFile(file)).equals(onDisk)).toBe(true)
    const list = await versions()
    expect(list.map((v) => v.kind)).toEqual(['current', 'save', 'save'])
    const kept = await importXlsx((await store.read(file, list[0].id)).bytes)
    expect(text(kept, 'Plan', 4, 0)).toBe('not saved')
    // And back again.
    expect(await restoreVersion(list[0])).toBe(true)
    expect([input('Plan', 0, 0), input('Plan', 4, 0)]).toEqual(['two', 'not saved'])
  })
  it('restores the workbook without moving the user: the sheet and cell they are at stay, not those of then', async () => {
    const [, older] = await two(), stay = async (name: string) => {
      const s = wb().getSheetByName(name)!, active = { row: 7, col: 2 }
      doc().setActiveSheet(s.id); doc().setSelection({ active, ranges: [{ start: active, end: active }] })
      expect(await restoreVersion(older)).toBe(true)
      return [wb().getSheet(doc().activeSheetId)!.name, doc().selection.active, wb().props.windows?.length]
    }
    expect(await stay('Plan')).toEqual(['Plan', { row: 7, col: 2 }, 1])
    doc().setActiveSheet(wb().getSheetByName('Notes')!.id)
    expect(await stay('Notes')).toEqual(['Notes', { row: 7, col: 2 }, 1])
    // A sheet the version does not have.
    await cmd.addSheet(wb(), 'New')
    await until(() => wb().getSheetByName('New'))
    expect((await stay('New'))[0]).toBe('Plan')
  })
  it('where the windows are is no change: nothing to save, nothing to undo, nothing to compare', async () => {
    const [newer] = await two(), id = wb().getSheetByName('Plan')!.id
    cmd.setBookWindows(wb(), [{ sheet: id, sheets: { [id]: { top: { row: 9, col: 1 } } } }])
    await hostFor(wb())?.query('docInfo').catch(() => {})
    expect([doc().dirty, wb().canUndo, (await compareWithNow(newer))!.diff.sheets]).toEqual([false, false, []])
  })
  it('asks when the current contents cannot be kept, and changes nothing when the answer is no', async () => {
    const [, older] = await two()
    openReadOnly(wb())
    failAdd = true
    const before = wb(), no = restoreVersion(older)
    expect((await dialog('message')).message).toContain('The disk is full.')
    await answer('Cancel')
    expect([await no, wb() === before, input('Plan', 0, 0)]).toEqual([false, true, 'two'])
    const yes = restoreVersion(older)
    await answer('Restore Anyway')
    expect(await yes).toBe(true)
    // Opened read-only: it stays so.
    expect([input('Plan', 0, 0), isReadOnly(wb())]).toEqual(['one', true])
  })
  it('names what the window shows now; such a version stays', async () => {
    await two()
    await store.setLimits({ ...DEFAULT_LIMITS, perWorkbook: 1 })
    const v = await keepNow('Before the audit')
    await saved(await book({ Plan: { A1: 'three' } }))
    const list = await versions()
    expect(list.find((x) => x.id === v.id)?.name).toBe('Before the audit')
  })
  it('keeps versions of an encrypted workbook encrypted, asks for an older password, and warns before readable copies', async () => {
    const first = await seal(await book({ Plan: { A1: 'secret one' } }), 'old'), plain = await book({ Plan: { A1: 'secret two' } })
    await saved(first); await saved(await seal(plain, 'new'))
    await show(plain, 'new')
    const list = await versions()
    expect(list.map((v) => v.encrypted)).toEqual([true, true])
    await summarise(() => true)
    expect((await versions()).some((v) => v.summary)).toBe(false)
    // The window's own password opens the newer one.
    expect((await compareWithNow(list[0]))!.diff.cells).toBe(0)
    const asked = compareWithNow(list[1]), d = await dialog('password')
    await expect(d.submit('new')).rejects.toThrow(/not correct/)
    await d.submit('old')
    useUi.setState({ dialog: null })
    expect((await asked)!.diff.cells).toBe(1)
    // Unsaved contents become an encrypted version as well.
    await cmd.setCellInput(wb(), wb().sheets[0].id, 5, 0, 'more')
    const now = await keepNow()
    expect([now.encrypted, isEncryptedFile((await store.read(file, now.id)).bytes)]).toEqual([true, true])
    // Restored, the workbook keeps the password it has now.
    const restoring = restoreVersion(list[1]), again = await dialog('password')
    await again.submit('old')
    useUi.setState({ dialog: null })
    expect(await restoring).toBe(true)
    expect([input('Plan', 0, 0), isEncrypted(wb()), locks.password(1, lockArg(wb())[0])]).toEqual(['secret one', true, 'new'])
    // Without a password now: taking cells from a protected version is asked about.
    setLock(wb(), undefined)
    const beside = compareWithNow(list[0]), pw = await dialog('password')
    await pw.submit('new'); useUi.setState({ dialog: null }); await beside
    const no = takeCells(list[0], [{ sheet: 'Plan', cells: [{ row: 0, col: 0 }] }])
    await answer('Cancel')
    expect([await no, input('Plan', 0, 0)]).toEqual([false, 'secret one'])
  })
  it('gives up without a password, and changes nothing', async () => {
    await saved(await seal(await book({ Plan: { A1: 'x' } }), 'pw'))
    await show(await book({ Plan: { A1: 'y' } }))
    const [v] = await versions(), r = restoreVersion(v)
    ;(await dialog('password')).onCancel?.()
    expect([await r, input('Plan', 0, 0), doc().dirty]).toEqual([false, 'y', false])
  })
  it('says so when a stored version is damaged, and leaves the document alone', async () => {
    const [, older] = await two(), root = join(dir, 'Versions'), { readdir } = await import('node:fs/promises')
    const folder = (await readdir(root, { withFileTypes: true })).find((e) => e.isDirectory())!.name
    await writeFile(join(root, folder, `${older.id}.xlsx`), 'not a workbook')
    await expect(restoreVersion(older)).rejects.toThrow(/damaged|changed|not/i)
    expect([input('Plan', 0, 0), doc().dirty]).toEqual(['two', false])
  })
  it('shows a version in its own window: read-only and without a file', async () => {
    expect(await openPending()).toBe(false)
    const info = { id: 'x', savedAt: Date.now(), size: 1, hash: '', kind: 'save' } as VersionInfo
    pending = { bytes: await book({ Plan: { A1: 'old' } }), info, title: 'Budget.xlsx' }
    expect(await openPending()).toBe(true)
    expect([input('Plan', 0, 0), isReadOnly(wb()), doc().filePath, doc().dirty]).toEqual(['old', true, null, false])
    pending = { bytes: await seal(await book({ Plan: { A1: 'old' } }), 'pw'), info, title: 'Budget.xlsx' }
    const r = openPending()
    ;(await dialog('password')).onCancel?.()
    await r
    expect(closed).toBe(1)
  })
})
