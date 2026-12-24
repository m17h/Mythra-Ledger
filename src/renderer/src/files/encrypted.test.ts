/** Opening, saving and re-locking encrypted workbooks through the real file commands, with the real document store (both document modes). */
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'

const hook = vi.hoisted(() => ({ cleanup: undefined as (() => void) | undefined }))
vi.mock('react', async (original) => ({ ...(await original<object>()), useRef: (value: unknown) => ({ current: value }), useEffect: (effect: () => (() => void) | void) => { hook.cleanup = effect() || undefined } }))
import { createEngine } from '@core/engine'
import * as core from '@core/commands'
import { exportXlsx, importXlsx } from '@core/io/xlsx'
import { buildZip } from '../../../main/io/zipWriter'
import { Workbook } from '@core/model/workbook'
import { decryptPackage, DecryptError, encryptPackage, isEncryptedFile } from '../../../main/crypto/office'
import { DocumentLocks } from '../../../main/locks'
import { cmd } from '../host/cmd'
import { loadRecovered, setRecoveryBridgeForTest, type RecoveryBridge } from '../recovery/autorecover'
import { useDoc } from '../state/doc'
import { useUi, type DialogState } from '../state/ui'
import { isEncrypted } from './lock'
import { useFileCommands } from './useFileCommands'

const concat = async (chunks: AsyncIterable<Uint8Array>) => { const out: Uint8Array[] = []; for await (const c of chunks) out.push(c); return new Uint8Array(Buffer.concat(out)) }
const sealed = (bytes: Uint8Array, password: string) => concat(encryptPackage([bytes], password))
async function book(value: string): Promise<Uint8Array> {
  const wb = new Workbook()
  createEngine(wb)
  core.setCellInput(wb, wb.sheets[0].id, 0, 0, value)
  return exportXlsx(wb)
}

let disk: Map<string, Uint8Array>, locks: DocumentLocks, api: any, run: (c: string) => void, open: (p: string) => void, errors: string[], nextPath: string | null
const store = async (bytes: Uint8Array, path: string, lock?: string) => { const pw = locks.password(1, lock); disk.set(path, pw ? await sealed(bytes, pw) : bytes); return path }
const until = async (what: string, ok: () => unknown) => { for (let i = 0; !ok(); i++) { if (i > 2000) throw new Error(`Waited for ${what}: ${errors.join('; ')}`); await new Promise((r) => setTimeout(r, 5)) } }
const dialog = async <T extends DialogState['type']>(type: T) => { await until(type, () => useUi.getState().dialog?.type === type); return useUi.getState().dialog as Extract<DialogState, { type: T }> }
const a1 = () => { const wb = useDoc.getState().workbook; return wb.sheets[0].getValue(0, 0) }
const settled = async () => { await new Promise((r) => setTimeout(r, 30)); await until('the document', () => useUi.getState().status === null || !/Opening|Calculating|Saving/.test(useUi.getState().status!)) }

beforeEach(() => {
  disk = new Map(); locks = new DocumentLocks(); errors = []; nextPath = null
  useUi.setState({ dialog: null, status: null })
  api = {
    files: {
      read: async (p: string) => disk.get(p)!.slice(), openDialog: async () => nextPath, saveAsDialog: async () => nextPath, pathForFile: () => '',
      save: store, savePackage: async (pkg: any, path: string, lock?: string) => store(new Uint8Array(Buffer.concat((await buildZip(pkg)).chunks)), path, lock),
      exportCsv: vi.fn(), exportOds: vi.fn()
    },
    app: {
      onCommand: (cb: any) => { run = cb; return () => {} }, onDirtyQuery: () => () => {}, onOpenFile: (cb: any) => { open = cb; return () => {} },
      setTitle: () => {}, respondDirtyQuery: () => {}, showError: async (m: string) => { errors.push(m) }, confirmReplace: async () => true, close: () => {}, newWindow: () => {}
    },
    security: {
      decrypt: async (bytes: Uint8Array, password: string) => {
        try { return { bytes: await decryptPackage(bytes, password), journal: '', lock: locks.create(1, password) } } catch (e) { if (e instanceof DecryptError) return { failure: e.reason, message: e.message }; throw e }
      },
      lock: async (p: string) => locks.create(1, p), setCurrent: (id: string | null) => locks.setCurrent(1, id), release: (id: string) => locks.release(1, id)
    }
  }
  vi.stubGlobal('window', Object.assign(new EventTarget(), { api }))
  useFileCommands()
})
afterEach(() => { hook.cleanup?.(); useUi.setState({ dialog: null }); vi.unstubAllGlobals() })

describe('encrypted workbooks in the window', { timeout: 60_000 }, () => {
  it('asks until the password is right, stays encrypted when saved, and forgets it when asked to', async () => {
    disk.set('/t/Secret.xlsx', await sealed(await book('hidden'), 'right'))
    open('/t/Secret.xlsx')
    const d = await dialog('password')
    await expect(d.submit('wrong')).rejects.toThrow('The password is not correct')
    await d.submit('right')
    useUi.setState({ dialog: null })
    await until('the file', () => a1() === 'hidden')
    await settled()
    const wb = useDoc.getState().workbook
    expect([isEncrypted(wb), useDoc.getState().dirty, locks.isLocked(1)]).toEqual([true, false, true])
    await cmd.setCellInput(wb, wb.sheets[0].id, 1, 0, 'more')
    run('file.save')
    await until('the save', () => !useDoc.getState().dirty)
    expect(isEncryptedFile(disk.get('/t/Secret.xlsx')!)).toBe(true)
    expect((await importXlsx(await decryptPackage(disk.get('/t/Secret.xlsx')!, 'right'))).sheets[0].getValue(1, 0)).toBe('more')
    // Save As keeps it too.
    nextPath = '/t/Copy.xlsx'
    run('file.saveAs')
    await until('the copy', () => disk.has('/t/Copy.xlsx') && useDoc.getState().filePath === '/t/Copy.xlsx')
    expect(isEncryptedFile(disk.get('/t/Copy.xlsx')!)).toBe(true)
    // A CSV cannot be encrypted: it asks first.
    run('file.exportCsv')
    ;(await dialog('message')).onResult!('Cancel')
    useUi.setState({ dialog: null })
    await settled()
    expect(api.files.exportCsv).not.toHaveBeenCalled()
    run('file.exportOds')
    expect((await dialog('message')).message).toContain('An OpenDocument file cannot be')
    ;(await dialog('message')).onResult!('Cancel')
    useUi.setState({ dialog: null })
    await settled()
    expect(api.files.exportOds).not.toHaveBeenCalled()
    // Clearing the password: unsaved until the plain file is written.
    run('file.encrypt')
    const e = await dialog('encrypt')
    expect(e.encrypted).toBe(true)
    await e.submit('')
    useUi.setState({ dialog: null })
    expect([isEncrypted(wb), useDoc.getState().dirty]).toEqual([false, true])
    run('file.save')
    await until('the plain save', () => !useDoc.getState().dirty)
    expect(isEncryptedFile(disk.get('/t/Copy.xlsx')!)).toBe(false)
    expect(errors).toEqual([])
  })

  it('keeps the document and its password when the next open is given up', async () => {
    disk.set('/t/A.xlsx', await sealed(await book('first'), 'a'))
    disk.set('/t/B.xlsx', await sealed(await book('second'), 'b'))
    disk.set('/t/Bad.xlsx', (await sealed(await book('bad'), 'c')).map((b, i, all) => (i === all.length - 1600 ? b ^ 1 : b)))
    disk.set('/t/Plain.xlsx', await book('plain'))
    open('/t/A.xlsx')
    await (await dialog('password')).submit('a')
    useUi.setState({ dialog: null })
    await until('A', () => a1() === 'first')
    await settled()
    open('/t/B.xlsx')
    ;(await dialog('password')).onCancel!()
    useUi.setState({ dialog: null })
    open('/t/Bad.xlsx')
    await (await dialog('password')).submit('c')
    useUi.setState({ dialog: null })
    await until('the refusal', () => errors.length)
    expect(errors[0]).toMatch(/damaged|changed/)
    expect([a1(), isEncrypted(useDoc.getState().workbook), locks.isLocked(1)]).toEqual(['first', true, true])
    // The next document has no password: neither has its file.
    open('/t/Plain.xlsx')
    await until('the plain file', () => a1() === 'plain')
    await settled()
    expect([isEncrypted(useDoc.getState().workbook), locks.isLocked(1)]).toEqual([false, false])
  })

  it('encrypts a new workbook from its first save', async () => {
    useDoc.getState().setWorkbook(new Workbook(), null)
    await settled()
    run('file.encrypt')
    await (await dialog('encrypt')).submit('fresh')
    useUi.setState({ dialog: null })
    nextPath = '/t/New.xlsx'
    run('file.save')
    await until('the save', () => disk.has('/t/New.xlsx') && !useDoc.getState().dirty)
    await expect(decryptPackage(disk.get('/t/New.xlsx')!, 'fresh')).resolves.toBeInstanceOf(Uint8Array)
  })

  it('brings back a recovery copy only with the password, and leaves it alone otherwise', async () => {
    const bytes = await sealed(await book('recovered'), 'pw'), adopt = vi.fn(async () => {})
    setRecoveryBridgeForTest({ save: async () => ({ savedAt: 1 }), clear: async () => {}, adopt, read: async () => ({ bytes: bytes.slice(), journal: '', info: { id: 'r', sessionId: 's', path: null, title: 'Plans', savedAt: 1 } }) } as unknown as RecoveryBridge)
    try {
      const given = loadRecovered('r')
      ;(await dialog('password')).onCancel!()
      expect([await given, adopt.mock.calls.length]).toEqual([false, 0])
      useUi.setState({ dialog: null })
      const done = loadRecovered('r')
      await (await dialog('password')).submit('pw')
      expect(await done).toBe(true)
      expect([a1(), isEncrypted(useDoc.getState().workbook), locks.isLocked(1), useDoc.getState().dirty, adopt.mock.calls.length]).toEqual(['recovered', true, true, true, 1])
    } finally { setRecoveryBridgeForTest(null) }
  })
})
