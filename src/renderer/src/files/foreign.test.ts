/** Opening .xls, .xlsb and .ods files through the real file commands, with the real document store (both document modes). */
import { readFileSync } from 'node:fs'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'

const hook = vi.hoisted(() => ({ cleanup: undefined as (() => void) | undefined }))
vi.mock('react', async (original) => ({ ...(await original<object>()), useRef: (value: unknown) => ({ current: value }), useEffect: (effect: () => (() => void) | void) => { hook.cleanup = effect() || undefined } }))
import { importXlsx } from '@core/io/xlsx'
import { Workbook } from '@core/model/workbook'
import { buildZip } from '../../../main/io/zipWriter'
import { DecryptError } from '../../../main/crypto/office'
import { decryptXls } from '../../../main/crypto/xls'
import { DocumentLocks } from '../../../main/locks'
import { cmd } from '../host/cmd'
import { useDoc } from '../state/doc'
import { useUi, type DialogState } from '../state/ui'
import { isEncrypted } from './lock'
import { useFileCommands } from './useFileCommands'

const file = (name: string) => new Uint8Array(readFileSync(new URL(`../../../core/io/foreign/fixtures/${name}`, import.meta.url)))
let disk: Map<string, Uint8Array>, locks: DocumentLocks, api: any, run: (c: string) => void, open: (p: string) => void, errors: string[], nextPath: string | null, suggested: (string | undefined)[]
const until = async (what: string, ok: () => unknown) => { for (let i = 0; !ok(); i++) { if (i > 3000) throw new Error(`Waited for ${what}: ${errors.join('; ')}`); await new Promise((r) => setTimeout(r, 5)) } }
const dialog = async <T extends DialogState['type']>(type: T) => { await until(type, () => useUi.getState().dialog?.type === type); return useUi.getState().dialog as Extract<DialogState, { type: T }> }
const at = (r: number, c: number) => useDoc.getState().workbook.sheets[0].getValue(r, c)
const settled = async () => { await new Promise((r) => setTimeout(r, 30)); await until('the document', () => useUi.getState().status === null || !/Opening|Calculating|Saving/.test(useUi.getState().status!)) }

beforeEach(() => {
  disk = new Map(); locks = new DocumentLocks(); errors = []; nextPath = null; suggested = []
  useUi.setState({ dialog: null, status: null, notice: null })
  const store = async (bytes: Uint8Array, path: string) => { disk.set(path, bytes); return path }
  api = {
    files: {
      read: async (p: string) => disk.get(p)!.slice(), openDialog: async () => nextPath, saveAsDialog: async (s?: string) => { suggested.push(s); return nextPath }, pathForFile: () => '',
      save: store, savePackage: async (pkg: any, path: string) => store(new Uint8Array(Buffer.concat((await buildZip(pkg)).chunks)), path), exportCsv: vi.fn(), exportOds: async (bytes: Uint8Array, s?: string) => { suggested.push(s); return nextPath && store(bytes, nextPath) }
    },
    app: {
      onCommand: (cb: any) => { run = cb; return () => {} }, onDirtyQuery: () => () => {}, onOpenFile: (cb: any) => { open = cb; return () => {} },
      setTitle: () => {}, respondDirtyQuery: () => {}, showError: async (m: string) => { errors.push(m) }, confirmReplace: async () => true, close: () => {}, newWindow: () => {}
    },
    security: {
      decrypt: async (bytes: Uint8Array, password: string) => { try { return { bytes: decryptXls(bytes, password), journal: '', lock: locks.create(1, password) } } catch (e) { if (e instanceof DecryptError) return { failure: e.reason, message: e.message }; throw e } },
      lock: async (p: string) => locks.create(1, p), setCurrent: (id: string | null) => locks.setCurrent(1, id), release: (id: string) => locks.release(1, id)
    }
  }
  vi.stubGlobal('window', Object.assign(new EventTarget(), { api }))
  useDoc.getState().setWorkbook(new Workbook(), null)
  useFileCommands()
})
afterEach(() => { hook.cleanup?.(); useUi.setState({ dialog: null, notice: null }); vi.unstubAllGlobals() })

describe('workbooks of other formats in the window', { timeout: 60_000 }, () => {
  it.each(['book.xls', 'book.xlsb', 'book.ods'])('%s opens, and saves as .xlsx under another name', async (name) => {
    disk.set(`/t/${name}`, file(name))
    open(`/t/${name}`)
    await until('the file', () => at(1, 2) === 'Apple')
    await settled()
    const wb = useDoc.getState().workbook
    expect([useDoc.getState().dirty, useDoc.getState().filePath, wb.sheets[0].getCell(1, 5)?.formula, useUi.getState().notice]).toEqual([false, `/t/${name}`, 'D2*E2', null])
    await cmd.setCellInput(wb, wb.sheets[0].id, 1, 3, '10')
    await until('the calculation', () => at(1, 5) === 15)
    nextPath = '/t/new.xlsx'
    run('file.save')
    await until('the save', () => disk.has('/t/new.xlsx') && !useDoc.getState().dirty)
    expect([suggested, useDoc.getState().filePath, disk.get(`/t/${name}`)!.length]).toEqual([['/t/book.xlsx'], '/t/new.xlsx', file(name).length])
    const saved = await importXlsx(disk.get('/t/new.xlsx')!)
    expect([saved.sheets[0].getValue(1, 5), saved.sheets[1].getCell(0, 1)?.formula]).toEqual([15, 'SUM(Quantities)'])
    // From here on it is an ordinary workbook.
    await cmd.setCellInput(wb, wb.sheets[0].id, 1, 3, '11')
    run('file.save')
    await until('the second save', () => !useDoc.getState().dirty)
    expect([suggested.length, errors]).toEqual([1, []])
  })

  it('is exported as .ods, saying what that leaves out, and the document stays what it was', async () => {
    disk.set('/t/book.xls', file('book.xls'))
    open('/t/book.xls')
    await until('the file', () => at(1, 2) === 'Apple')
    await settled()
    const wb = useDoc.getState().workbook
    await cmd.setCellInput(wb, wb.sheets[0].id, 1, 3, '10')
    await until('the calculation', () => at(1, 5) === 15)
    await cmd.createTable(wb, wb.sheets[1].id, { start: { row: 0, col: 9 }, end: { row: 2, col: 10 } })
    run('file.exportOds')
    await until('the cancelled dialog', () => suggested.length === 1)
    await settled()
    expect([useUi.getState().notice, disk.size]).toEqual([null, 1])
    nextPath = '/t/out.ods'
    run('file.exportOds')
    await until('the notice', () => useUi.getState().notice)
    expect([suggested, useDoc.getState().filePath, useDoc.getState().dirty, errors]).toEqual([['/t/book.ods', '/t/book.ods'], '/t/book.xls', true, []])
    expect(useUi.getState().notice!.text).toMatch(/^Not in the OpenDocument file: .*1 table/)
    open('/t/out.ods')
    await until('the copy', () => useDoc.getState().filePath === '/t/out.ods')
    await settled()
    expect([at(1, 5), useDoc.getState().workbook.sheets[0].getCell(1, 5)?.formula]).toEqual([15, 'D2*E2'])
  })

  it('is not written over when it is called .xlsx, and a text called .xls is explained', async () => {
    disk.set('/t/Wrong.xlsx', file('book.xls'))
    disk.set('/t/Page.xls', new TextEncoder().encode('<html><table><tr><td>1</td></tr></table></html>'))
    open('/t/Wrong.xlsx')
    await until('the file', () => at(1, 2) === 'Apple')
    await settled()
    const wb = useDoc.getState().workbook
    await cmd.setCellInput(wb, wb.sheets[0].id, 0, 0, 'x')
    nextPath = '/t/Wrong.xlsx'
    run('file.save')
    await until('the refusal', () => errors.length)
    expect([errors[0], suggested, disk.get('/t/Wrong.xlsx')!.length]).toEqual([expect.stringContaining('another format'), ['/t/Wrong - Copy.xlsx'], file('book.xls').length])
    open('/t/Page.xls')
    await until('the message', () => errors.length > 1)
    expect([errors[1], at(0, 0)]).toEqual([expect.stringContaining('is not a workbook'), 'x'])
  })

  it('old encryption: the password is asked for only when the user chose one', async () => {
    disk.set('/t/Structure.xls', file('protected.xls'))
    disk.set('/t/Secret.xls', file('rc4-capi.xls'))
    open('/t/Structure.xls')
    await until('the protected file', () => useDoc.getState().workbook.sheets[0].name === 'Password')
    await settled()
    expect([useUi.getState().dialog, isEncrypted(useDoc.getState().workbook), locks.isLocked(1), !!useDoc.getState().workbook.sheets[0].props.protection]).toEqual([null, false, false, true])
    open('/t/Secret.xls')
    const d = await dialog('password')
    await expect(d.submit('wrong')).rejects.toThrow('not correct')
    await d.submit('test-pass')
    useUi.setState({ dialog: null })
    await until('the encrypted file', () => at(0, 0) === 'secret')
    await settled()
    // It stays encrypted in the new format.
    expect([isEncrypted(useDoc.getState().workbook), locks.isLocked(1), errors]).toEqual([true, true, []])
  })
})
