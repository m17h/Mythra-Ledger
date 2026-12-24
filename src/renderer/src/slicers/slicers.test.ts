/** Slicers in the window, with the DocumentHost off and (CELLAR_DOCHOST=1) on: choosing, their commands, saving and recovery. */
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { createEngine } from '@core/engine'
import { importXlsxFast } from '@core/io/fastImport'
import { slicerCache, slicerData } from '@core/slicers/state'
import { RecoveryStore } from '../../../main/recovery/store'
import { HostState, runHostSave } from '../../../main/io/ioHost/hostCore'
import { validRendererSave } from '../../../main/io/ioHost/protocol'
import { isEnabled, run } from '../commands/registry'
import { backgroundSave } from '../files/backgroundSave'
import { cmd } from '../host/cmd'
import { hostClient } from '../host/current'
import { installObjectSelectionTracking, useObjects } from '../objects/state'
import { registerObjectActions } from '../objects/objectActions'
import { registerActions } from '../commands/actions'
import { flushJournal, journalNeedsSnapshot, loadRecovered, noteDirtyTransition, recordChange, recoveryIdle, saveRecoveryNow, setRecoveryBridgeForTest, type RecoveryBridge } from '../recovery/autorecover'
import { onDocChange, useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { choose, registerSlicerActions, selectedSlicers, slicerKey, slicerTarget, useSlicerUi } from './slicerActions'

registerActions(); registerObjectActions(); registerSlicerActions(); installObjectSelectionTracking()
const FILE = new URL('../../../core/io/slicers/fixtures/slicers.xlsx', import.meta.url)
let dir = '', store: RecoveryStore, unwire = () => {}
const state = new HostState()
const info = (m: { path: string | null; title: string }) => ({ id: 'p1', sessionId: 's', path: m.path, title: m.title, savedAt: Date.now() })
const bridge: RecoveryBridge = {
  save: async () => ({ savedAt: 1 }), clear: async () => { await store.remove('p1') }, read: async () => store.readWithJournal('p1'), adopt: async () => {},
  saveHost: async (request, meta) => { const valid = validRendererSave(structuredClone(request)); await store.saveSnapshot(info(meta), (path) => runHostSave({ ...valid, path }, state).then(() => {})); return { savedAt: Date.now() } },
  journal: async (text, meta, fileBase) => { await store.appendJournal(info(meta), text, fileBase ? { fileBase } : undefined); return { savedAt: 1 } }
}
const doc = () => useDoc.getState().workbook
const until = async (test: () => boolean) => { for (let i = 0; i < 500 && !test(); i++) await new Promise((r) => setTimeout(r, 10)); expect(test()).toBe(true) }
const at = (name: string) => { for (const s of doc().sheets) for (const o of s.props.shapes ?? []) if (o.name === name) return { sheetId: s.id, shape: o }; throw new Error(`no ${name}`) }
const table = () => doc().sheets[0].props.tables[0]
const chosen = () => table().filter?.columns[1]?.values
const pivot = (name: string) => doc().sheets.flatMap((s) => s.props.pivots ?? []).find((p) => p.name === name)!
const select = (name: string) => { const { sheetId, shape } = at(name); useDoc.getState().setActiveSheet(sheetId); useObjects.getState().select({ sheetId, id: shape.id, kind: 'shape' }); return { sheetId, id: shape.id } }

beforeEach(async () => {
  dir = await mkdtemp(join(tmpdir(), 'cellar-slicers-'))
  store = new RecoveryStore(join(dir, 'AutoRecover')); setRecoveryBridgeForTest(bridge)
  const file = join(dir, 'Slicers.xlsx'), bytes = new Uint8Array(await readFile(FILE))
  await writeFile(file, bytes)
  const wb = await importXlsxFast(bytes)
  createEngine(wb); useDoc.getState().setWorkbook(wb, file)
  hostClient()?.journal('enable')
  const off = onDocChange(recordChange)
  let dirty = false
  const unsub = useDoc.subscribe((st) => { if (st.dirty && !dirty) noteDirtyTransition(st.workbook, st.filePath); dirty = st.dirty })
  unwire = () => { off(); unsub() }
  useUi.setState({ dialog: null })
})
afterEach(async () => { unwire(); setRecoveryBridgeForTest(null); hostClient()?.journal('disable'); await rm(dir, { recursive: true, force: true }) })

describe('slicers in the window', { timeout: 60_000 }, () => {
  it('filter their table and PivotTables, and are undone', async () => {
    const { sheetId, id } = select('Region')
    expect(chosen()).toHaveLength(3)
    await choose(sheetId, id, { items: ['East'] })
    await until(() => chosen()?.join() === 'East')
    expect(isEnabled('slicer.clear')).toBe(true)
    run('slicer.clear')
    await until(() => !table().filter?.columns[1])
    run('edit.undo'); await until(() => chosen()?.join() === 'East')
    run('edit.undo'); await until(() => chosen()?.length === 3)
    // One slicer, two PivotTables; the field button of the report shows the same.
    const rep = select('Rep')
    await choose(rep.sheetId, rep.id, { items: ['Bob'] })
    const hidden = (name: string) => { const p = pivot(name); return [...p.rows, ...p.cols, ...(p.offReport ?? [])].find((f) => f.field === 'Rep')?.hidden?.length ?? p.filters.find((f) => f.field === 'Rep')?.selected?.length }
    await until(() => hidden('PT1') === 4 || hidden('PT1') === 1)
    expect(hidden('PT2')).toBeTruthy()
    const c = slicerCache(doc(), selectedSlicers()![0].shape.slicer.cache)!
    expect(slicerData(doc(), [c.id])[c.id].items.filter((x) => x.on).map((x) => x.text)).toEqual(['Bob'])
  })

  it('have their commands and keys', () => {
    const { id } = select('Region')
    expect(isEnabled('slicer.connections')).toBe(false)
    run('slicer.settings'); expect(useUi.getState().dialog).toMatchObject({ type: 'slicerSettings', id })
    const key = { key: 'ß', code: 'KeyS', altKey: true, ctrlKey: false, metaKey: false, shiftKey: false }
    expect(slicerKey(key, id)).toBe(true); expect(useSlicerUi.getState().multi.has(id)).toBe(true)
    run('slicer.multi'); expect(useSlicerUi.getState().multi.has(id)).toBe(false)
    expect(slicerKey({ ...key, ctrlKey: true }, id)).toBe(false)
    select('When'); expect(isEnabled('slicer.multi')).toBe(false); expect(isEnabled('slicer.connections')).toBe(true)
    // Elsewhere: they are asked for a table or PivotTable.
    useObjects.setState({ selected: null }); useUi.setState({ dialog: null })
    useDoc.getState().setActiveSheet(doc().sheets[0].id); useDoc.getState().setSelection({ active: { row: 90, col: 20 }, ranges: [{ start: { row: 90, col: 20 }, end: { row: 90, col: 20 } }] })
    expect(slicerTarget()).toBeNull()
    run('insert.slicer'); expect(useUi.getState().dialog?.type).toBe('message')
  })

  it('come back after a crash', async () => {
    const { sheetId, id } = select('Region')
    cmd.setSlicerView(doc(), sheetId, [id], { columns: 2 }); await until(() => at('Region').shape.slicer!.columns === 2)
    await choose(sheetId, id, { items: ['East'] })
    await until(() => chosen()?.join() === 'East')
    // Filters and objects are not journaled: the next AutoRecover save is a snapshot.
    expect(journalNeedsSnapshot()).toBe(true)
    await saveRecoveryNow(true)
    cmd.setCellInput(doc(), sheetId, 1, 2, 'later'); await until(() => doc().getSheet(sheetId)!.getValue(1, 2) === 'later')
    await flushJournal(); await recoveryIdle(); unwire()
    await loadRecovered('p1')
    expect(chosen()).toEqual(['East'])
    expect(at('Region').shape.slicer!.columns).toBe(2)
    expect(doc().getSheet(at('Region').sheetId)!.getValue(1, 2)).toBe('later')
    const c = slicerCache(doc(), at('Region').shape.slicer!.cache)!
    expect(slicerData(doc(), [c.id])[c.id].items.filter((x) => x.on).map((x) => x.text)).toEqual(['East'])
    const path = join(dir, 'Out.xlsx')
    expect((await backgroundSave(doc(), path, { saveHost: async (request: unknown) => { await runHostSave({ ...validRendererSave(structuredClone(request)), path }, state); return { path } } } as never)).kind).toBe('saved')
    const wb = await importXlsxFast(new Uint8Array(await readFile(path)))
    expect(wb.props.slicers).toHaveLength(13)
    expect(wb.sheets[0].props.tables[0].filter?.columns[1]?.values).toEqual(['East'])
  })
})
