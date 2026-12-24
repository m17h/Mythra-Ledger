/**
 * Content the app only preserves (core/io/preserve) through background saves, AutoRecover
 * snapshots and journal recovery, in the renderer and (CELLAR_DOCHOST=1) on the DocumentHost.
 */
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { createEngine } from '@core/engine'
import { importXlsxFast } from '@core/io/fastImport'
import { fileFacts } from '@core/io/preserve'
import { everythingFile, Package, VBA_BYTES } from '@core/io/preserve/fixture'
import { THEME1_XML } from '@core/io/save/theme1'
import type { Workbook } from '@core/model/workbook'
import { RecoveryStore } from '../../../main/recovery/store'
import { HostState, runHostSave } from '../../../main/io/ioHost/hostCore'
import { validRendererSave } from '../../../main/io/ioHost/protocol'
import { backgroundSave } from '../files/backgroundSave'
import { cmd } from '../host/cmd'
import { hostClient } from '../host/current'
import { onDocChange, useDoc } from '../state/doc'
import { flushJournal, loadRecovered, noteDirtyTransition, recordChange, recoveryIdle, saveRecoveryNow, setRecoveryBridgeForTest, type RecoveryBridge } from './autorecover'

let dir = '', store: RecoveryStore, unwire = () => {}
const calls: string[] = []
const info = (m: { path: string | null; title: string }) => ({ id: 'p1', sessionId: 's', path: m.path, title: m.title, savedAt: Date.now() })
const state = new HostState()
const bridge: RecoveryBridge = {
  save: async () => { calls.push('save'); return { savedAt: 1 } },
  clear: async () => { await store.remove('p1') },
  read: async () => store.readWithJournal('p1'),
  adopt: async () => {},
  saveHost: async (request, meta) => {
    calls.push('snapshot')
    const valid = validRendererSave(structuredClone(request))
    await store.saveSnapshot(info(meta), (path) => runHostSave({ ...valid, path }, state).then(() => {}))
    return { savedAt: Date.now() }
  },
  journal: async (text, meta, fileBase) => { calls.push(fileBase ? 'journal:file' : 'journal'); await store.appendJournal(info(meta), text, fileBase ? { fileBase } : undefined); return { savedAt: 1 } }
}

beforeEach(async () => {
  dir = await mkdtemp(join(tmpdir(), 'cellar-keep-'))
  store = new RecoveryStore(join(dir, 'AutoRecover'))
  calls.length = 0
  setRecoveryBridgeForTest(bridge)
})
afterEach(async () => { unwire(); unwire = () => {}; setRecoveryBridgeForTest(null); hostClient()?.journal('disable'); await rm(dir, { recursive: true, force: true }) })

const doc = () => useDoc.getState().workbook
const sheet = (wb: Workbook, name: string) => wb.getSheetByName(name)!
const until = async (test: () => boolean) => { for (let i = 0; i < 500 && !test(); i++) await new Promise((r) => setTimeout(r, 10)); expect(test()).toBe(true) }

async function open(): Promise<string> {
  const file = join(dir, 'Tool.xlsm'), bytes = await everythingFile(THEME1_XML, { macros: true })
  await writeFile(file, bytes)
  const wb = await importXlsxFast(bytes)
  // The sheet is protected in the file; its content is what these tests change.
  for (const s of wb.sheets) cmd.unprotectSheet(wb, s.id, undefined, { origin: 'import' })
  createEngine(wb)
  useDoc.getState().setWorkbook(wb, file)
  hostClient()?.journal('enable')
  const off = onDocChange(recordChange)
  let dirty = false
  const unsub = useDoc.subscribe((st) => { if (st.dirty && !dirty) noteDirtyTransition(st.workbook, st.filePath); dirty = st.dirty })
  unwire = () => { off(); unsub() }
  return file
}

/** Save through the io-host, as the app does. */
async function save(name: string): Promise<Package> {
  const path = join(dir, name)
  const result = await backgroundSave(doc(), path, { saveHost: async (request: unknown) => { await runHostSave({ ...validRendererSave(structuredClone(request)), path }, state); return { path } } } as never)
  expect(result.kind).toBe('saved')
  const p = await Package.open(new Uint8Array(await readFile(path)))
  expect(p.problems()).toEqual([])
  return p
}

function expectKept(p: Package, rows: number) {
  expect(p.names(/pivotTables\/pivot|pivotCache\/pivot|slicers\/s|slicerCaches\/s|threadedComments\/t|persons\/p|externalLinks\/e|connections|customXml\/item|diagrams\//).length).toBeGreaterThanOrEqual(12)
  expect(p.bytes.get('xl/vbaProject.bin')).toEqual(VBA_BYTES)
  expect(p.text.get('[Content_Types].xml')).toContain('sheet.macroEnabled.main+xml')
  const data = p.sheet('Data')
  expect(data).toContain(`protectedRange sqref="B${2 + rows}:B${6 + rows}"`)
  expect(data).toContain('<t xml:space="preserve">inline </t></r>')
  expect(p.text.get('xl/styles.xml')).toContain('<gradientFill degree="90">')
  expect(p.text.get(p.related(p.sheetPart('Data'), 'drawing')[0])).toContain('name="Text Box 1"')
  expect(p.find(/charts\/chart(?!Ex)/)).toContain('<c:trendline>')
}

describe('preserved content outside a plain save', { timeout: 60_000 }, () => {
  it('survives background saves, also after edits and with cached blocks', async () => {
    await open()
    expectKept(await save('A.xlsm'), 0)
    const id = sheet(doc(), 'Data').id
    cmd.setCellInput(doc(), sheet(doc(), 'Lists').id, 8, 1, 'edit')
    await until(() => sheet(doc(), 'Lists').getValue(8, 1) === 'edit')
    expectKept(await save('B.xlsm'), 0)
    cmd.insertRows(doc(), id, 1, 2)
    await until(() => sheet(doc(), 'Data').getValue(3, 0) === 'North')
    const p = await save('C.xlsm')
    expectKept(p, 2)
    expect(p.sheet('Lists')).toContain('edit')
    const plain = await save('D.xlsx')
    expect(plain.names(/vba/)).toEqual([])
    expect(plain.text.get('[Content_Types].xml')).toContain('spreadsheetml.sheet.main+xml')
  })

  it('survives recovery from the file and its journal', async () => {
    await open()
    const data = sheet(doc(), 'Data')
    // B7 has rich text; A7 (also rich) is overwritten, so its runs must not come back.
    cmd.setCellInput(doc(), data.id, 6, 0, 'plain now')
    cmd.setCellInput(doc(), sheet(doc(), 'Lists').id, 8, 1, 'edit')
    await until(() => sheet(doc(), 'Lists').getValue(8, 1) === 'edit')
    await flushJournal(); await recoveryIdle()
    expect(calls).toEqual(['journal:file'])
    unwire()
    await loadRecovered('p1')
    expect(sheet(doc(), 'Data').getValue(6, 0)).toBe('plain now')
    const p = await save('Recovered.xlsm')
    expectKept(p, 0)
    expect(p.sheet('Data')).toContain('<c r="A7" t="inlineStr"><is><t>plain now</t></is></c>')
    expect(p.sheet('Lists')).toContain('edit')
  })

  it('survives recovery from a snapshot, with later edits in its journal', async () => {
    await open()
    cmd.insertRows(doc(), sheet(doc(), 'Data').id, 1, 2)
    await until(() => sheet(doc(), 'Data').getValue(3, 0) === 'North')
    await saveRecoveryNow(true)
    cmd.setCellInput(doc(), sheet(doc(), 'Lists').id, 8, 1, 'later')
    await until(() => sheet(doc(), 'Lists').getValue(8, 1) === 'later')
    await flushJournal(); await recoveryIdle()
    expect(calls).toEqual(['snapshot', 'journal'])
    unwire()
    await loadRecovered('p1')
    const facts = hostClient() ? await hostClient()!.query<{ losses: unknown[]; macros: boolean }>('fileFacts', {}) : await fileFacts(doc())
    expect(facts).toEqual({ losses: [], macros: true })
    const p = await save('Recovered.xlsm')
    expectKept(p, 2)
    expect(p.sheet('Data')).toMatch(/<r><rPr><b\/><sz val="11"\/><color theme="4"\/>/)
    expect(p.sheet('Lists')).toContain('later')
  })
})
