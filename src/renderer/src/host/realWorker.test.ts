// Regression tests against the REAL DocumentHost worker (worker_threads, structured clone, partial
// replica). See testing/realHost.ts. These cover the review's Critical/High repros.
import { afterEach, describe, expect, it } from 'vitest'
import { startRealHost, until, type RealHost } from './testing/realHost'
import { cmd } from './cmd'
import { cellKey as cellKeyOf } from '@core/model/address'
import { vi } from 'vitest'
import { hostFor, isStaleReplica, setHostClient } from './current'
import { saveViaHostPort } from './ioRoute'
import { backgroundSave } from '../files/backgroundSave'
import { HANG_MS } from './client'
import { handleHostFailure } from './failure'
import { withRanges } from './route'
import { chartFromRange } from '@core/charts/fromRange'
import { useDoc } from '../state/doc'
import { insertChart } from '../objects/objectActions'
import { runDocOp } from '../commands/actions'
import { installQuitGate, isQuitPending, withQuitWork } from '../lifecycle/quitGate'
import { Workbook } from '@core/model/workbook'
import { exportXlsx, importXlsx } from '@core/io/xlsx'
import { mkdtemp, readFile, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { HostState, runHostSave } from '../../../main/io/ioHost/hostCore'
import { validRendererSave } from '../../../main/io/ioHost/protocol'
import { everythingFile, Package, VBA_BYTES } from '@core/io/preserve/fixture'
import { THEME1_XML } from '@core/io/save/theme1'

async function numberedXlsx(rows: number): Promise<Uint8Array> {
  const wb = new Workbook()
  const s = wb.sheets[0]
  wb.withoutHistory(() => { for (let r = 0; r < rows; r++) { wb.setCell(s.id, r, 0, { value: r }); wb.setCell(s.id, r, 1, { value: rows - r }) } })
  return exportXlsx(wb)
}

/** Write a host save request the way the io-host does, and read the file back. */
async function writeAndRead(request: unknown): Promise<Workbook> {
  const dir = await mkdtemp(join(tmpdir(), 'cellar-rw-'))
  try {
    const path = join(dir, 'Book.xlsx')
    await runHostSave({ ...validRendererSave(request), path }, new HostState())
    return await importXlsx(new Uint8Array(await readFile(path)))
  } finally { await rm(dir, { recursive: true, force: true }) }
}

let host: RealHost | null = null
afterEach(async () => { await host?.close(); host = null })

describe('DocumentHost in a real worker', { timeout: 120_000 }, () => {
  it('boots, edits through the worker and installs the result tile', async () => {
    host = await startRealHost()
    const { client } = host
    const view = client.view
    const id = view.sheets[0].id
    client.setViewport(id, 0, 40, 0, 10)
    cmd.setCellInput(view, id, 0, 0, '41')
    cmd.setCellInput(view, id, 0, 1, '=A1+1')
    await until(() => view.getSheet(id)!.getValue(0, 1) === 42, 10_000, 'B1 = 42')
    expect(client.fullMirror).toBe(false)
  })

  it('#1 a save snapshot stays consistent while a row is inserted during encoding', async () => {
    const ROWS = 100_000
    host = await startRealHost()
    const { client } = host
    await client.load('xlsx', await numberedXlsx(ROWS), { name: 'Big.xlsx' })
    const view = client.view
    const id = view.sheets[0].id
    client.setViewport(id, 0, 40, 0, 10)
    let saved = false, insertBeforeSave = false, structural = false
    view.on((cs) => { if (cs.structural.length) structural = true })
    const save = client.saveSnapshot().then((r) => { saved = true; return r })
    cmd.insertRows(view, id, 0, 1)
    await until(() => structural || host!.errors.length > 0, 30_000, 'insert commit')
    expect(host.errors).toEqual([])
    insertBeforeSave = !saved
    const snap = await save
    await client.saveDone(snap.jobId, true, { epoch: snap.epoch })
    expect(insertBeforeSave).toBe(true) // the insert ran on the host while the save was encoding
    const back = (await writeAndRead(snap.request)).sheets[0]
    for (const r of [0, 4095, 4096, 40_000, 77_823, 77_824, ROWS - 1]) expect(back.getValue(r, 0)).toBe(r)
    expect(back.getValue(ROWS, 0)).toBeNull()
  })

  it('formatted text, cell styles, gradients and themes go through the worker and into the file', async () => {
    host = await startRealHost()
    const { client } = host, view = client.view, id = view.sheets[0].id
    client.setViewport(id, 0, 40, 0, 10)
    const at = (row: number) => view.styles.get(view.getSheet(id)!.styleIdAt(row, 0))
    const range = (row: number) => ({ start: { row, col: 0 }, end: { row, col: 0 } })
    cmd.setCellRich(view, id, 0, 0, 'H2O', [{ at: 0 }, { at: 1, font: { vertAlign: 'subscript', color: 'theme:accent1' } }, { at: 2 }])
    cmd.applyCellStyle(view, id, [range(1)], 'Accent1')
    cmd.formatRange(view, id, range(2), { fill: { gradient: { type: 'linear', degree: 90, stops: [{ position: 0, color: '#FFFFFF' }, { position: 1, color: 'theme:accent1' }] } } })
    cmd.createCellStyle(view, { name: 'Mine', style: { font: { bold: true } }, parts: ['font'] })
    cmd.setThemeColors(view, 'Own', { ...view.theme.colors, accent1: '#102030' })
    await until(() => view.theme.colors.accent1 === '#102030' && !!at(2).fill?.gradient && !!view.props.cellStyles, 10_000, 'results')
    expect(host.errors).toEqual([])
    expect(cmd.cellRuns(view, id, 0, 0)?.[1].font?.vertAlign).toBe('subscript')
    expect(at(1).named).toBe('Accent1')
    expect(view.shownStyle(view.getSheet(id)!.styleIdAt(1, 0)).fill?.color).toBe('#102030')
    cmd.modifyCellStyle(view, 'Accent1', { style: { fill: { color: 'theme:accent1' }, font: { italic: true } } })
    await until(() => !!at(1).font?.italic, 10_000, 'cells follow their style')
    view.undo()
    await until(() => !at(1).font?.italic, 10_000, 'undo')
    const snap = await client.saveSnapshot()
    const back = await writeAndRead(snap.request), s = back.sheets[0]
    await client.saveDone(snap.jobId, true, { epoch: snap.epoch })
    expect(back.theme.colors.accent1).toBe('#102030')
    expect(back.styles.get(s.styleIdAt(0, 0)).rich?.runs).toHaveLength(3)
    expect(back.styles.get(s.styleIdAt(1, 0)).named).toBe('Accent1')
    expect(back.styles.get(s.styleIdAt(2, 0)).fill?.gradient?.stops).toHaveLength(2)
    expect(back.props.cellStyles?.some((x) => x.name === 'Mine')).toBe(true)
  })

  it('keeps content the app does not model: it never leaves the worker, and is saved from there', async () => {
    host = await startRealHost()
    const { client } = host
    await client.load('xlsx', await everythingFile(THEME1_XML, { macros: true }), { name: 'Tool.xlsm' })
    const view = client.view, id = view.getSheetByName('Data')!.id
    client.setViewport(id, 0, 40, 0, 10)
    expect(await client.query('fileFacts', {})).toEqual({ losses: [], macros: true })
    expect(await client.query('fileFacts', { format: 'xlsx' })).toMatchObject({ losses: [{ kind: 'macros' }] })
    cmd.unprotectSheet(view, id)
    cmd.insertRows(view, id, 1, 2)
    expect(await client.barrier()).toBe(true)
    const snap = await client.saveSnapshot()
    const dir = await mkdtemp(join(tmpdir(), 'cellar-rw-'))
    try {
      const path = join(dir, 'Tool.xlsm')
      await runHostSave({ ...validRendererSave(snap.request), path }, new HostState())
      await client.saveDone(snap.jobId, true, { epoch: snap.epoch })
      const p = await Package.open(new Uint8Array(await readFile(path)))
      expect(p.problems()).toEqual([])
      expect(p.bytes.get('xl/vbaProject.bin')).toEqual(VBA_BYTES)
      expect(p.sheet('Data')).toContain('protectedRange sqref="B4:B8"')
      expect(p.sheet('Data')).toContain('<t xml:space="preserve">inline </t></r>')
    } finally { await rm(dir, { recursive: true, force: true }) }
  })

  it('#2 queued commands count as changes: a close check waits for them and sees the edit', async () => {
    const ROWS = 100_000
    host = await startRealHost()
    const { client } = host
    await client.load('xlsx', await numberedXlsx(ROWS), { name: 'Big.xlsx' })
    const view = client.view
    const id = view.sheets[0].id
    client.setViewport(id, 0, 40, 0, 10)
    const clean = view.historyToken
    // A long sort, then an edit, both still queued on the host.
    cmd.sortRange(view, id, { start: { row: 0, col: 0 }, end: { row: ROWS - 1, col: 1 } }, [{ col: 0, descending: true }])
    cmd.setCellInput(view, id, 5, 5, 'NEVER SAVED')
    // What a close/replace check sees right away: pending changes (never "clean").
    expect(view.hasPendingChanges).toBe(true)
    expect(client.pendingMutations).toBeGreaterThan(0)
    expect(view.historyToken).toBe(clean) // the mirrored history alone would wrongly say clean
    // The ordered barrier the close check awaits: afterwards history shows both commands.
    expect(await client.barrier()).toBe(true)
    expect(view.hasPendingChanges).toBe(false)
    expect(view.historyToken).not.toBe(clean)
    expect(view.undoLabel).toBeTruthy()
    expect(view.getSheet(id)!.getValue(5, 5)).toBe('NEVER SAVED')
    expect(view.getSheet(id)!.getValue(0, 0)).toBe(ROWS - 1)
  })

  it('#2 an Undo right after the first edit undoes it on the host', async () => {
    host = await startRealHost()
    const { client } = host
    const view = client.view
    const id = view.sheets[0].id
    client.setViewport(id, 0, 40, 0, 10)
    expect(view.canUndo).toBe(false)
    cmd.setCellInput(view, id, 0, 0, 'first edit')
    // Before the host has answered: Undo is available and is queued behind the edit.
    expect(view.canUndo).toBe(true)
    expect(view.undo()).toBe(true)
    expect(await client.barrier()).toBe(true)
    await until(() => view.getSheet(id)!.getValue(0, 0) === null, 10_000, 'A1 undone')
    expect(view.canUndo).toBe(false)
    expect(view.canRedo).toBe(true)
  })

  it('#3 a save of a replaced document never writes the replacement', async () => {
    host = await startRealHost()
    const { client } = host
    setHostClient(client)
    try {
      const a = client.view
      const epochA = client.epoch
      cmd.setCellInput(a, a.sheets[0].id, 0, 0, 'DOC A')
      expect(await client.barrier()).toBe(true)
      expect(hostFor(a)).toBe(client)
      // The user opens another document while a Save As of A waits (dialog, approval).
      await client.load('xlsx', await numberedXlsx(10), { name: 'B.xlsx' })
      const b = client.view
      expect(b).not.toBe(a)
      expect(client.epoch).not.toBe(epochA)
      expect(hostFor(a)).toBeNull()
      expect(isStaleReplica(a)).toBe(true)
      expect(isStaleReplica(b)).toBe(false)
      // The delayed save of A: nothing is written (neither B to A's destination nor A's replica).
      const bridge = { saveHost: vi.fn(async () => ({ path: 'C:/A.xlsx' })), approveHostSave: vi.fn(async () => ({ token: 't', path: 'C:/A.xlsx' })) }
      expect(await backgroundSave(a, 'C:/A.xlsx', bridge)).toEqual({ kind: 'cancelled' })
      expect(bridge.saveHost).not.toHaveBeenCalled()
      // The port route re-checks the epoch it started with.
      expect(await saveViaHostPort(client, {}, async () => ({ token: 't' }), { epoch: epochA })).toEqual({ kind: 'stale' })
      // And the worker itself refuses snapshots for A's epoch.
      await expect(client.saveSnapshot({ epoch: epochA })).rejects.toThrow()
      await expect(client.saveToIo('t', { epoch: epochA })).rejects.toThrow()
    } finally {
      setHostClient(null)
    }
  })

  it('#6 a crashed worker freezes the replica, refuses saves of it and hands over to recovery', async () => {
    const fatal: string[] = []
    host = await startRealHost({ hooks: { fatal: (r) => fatal.push(r) } })
    const { client } = host
    setHostClient(client)
    try {
      const view = client.view
      const id = view.sheets[0].id
      client.setViewport(id, 0, 40, 0, 10)
      cmd.setCellInput(view, id, 0, 0, 'kept by AutoRecover')
      expect(await client.barrier()).toBe(true)
      // The worker thread dies.
      await host.worker.worker.terminate()
      await until(() => fatal.length > 0, 10_000, 'fatal')
      expect(client.dead).toBeTruthy()
      expect(view.frozen).toBeTruthy()
      // No edit goes anywhere silently; Undo does nothing.
      expect(() => cmd.setCellInput(view, id, 1, 0, 'lost?')).toThrow(/can’t be edited/)
      expect(view.undo()).toBe(false)
      // A save never falls back to writing the partial replica.
      const bridge = { saveHost: vi.fn(async () => ({ path: 'C:/x.xlsx' })) }
      await expect(backgroundSave(view, 'C:/x.xlsx', bridge)).rejects.toThrow(/stopped/)
      expect(bridge.saveHost).not.toHaveBeenCalled()
      // Recovery hand-over: main is told (it keeps the AutoRecover entry and offers to recover).
      const hostFailed = vi.fn(async () => ({ action: 'recover' as const }))
      expect(await handleHostFailure(client, fatal[0], false, { hostFailed })).toBe('recover')
      expect(hostFailed).toHaveBeenCalledWith({ reason: fatal[0], hung: false })
    } finally {
      setHostClient(null)
    }
  })

  it('#6 the watchdog reports a host that stops answering, and clears when it answers again', async () => {
    const ROWS = 100_000
    const hung: boolean[] = []
    const prev = HANG_MS.value
    HANG_MS.value = 30
    try {
      host = await startRealHost({ hooks: { hung: (on) => hung.push(on) } })
      const { client } = host
      await client.load('xlsx', await numberedXlsx(ROWS), { name: 'Big.xlsx' })
      const view = client.view
      const id = view.sheets[0].id
      // A long synchronous operation on the host (nothing is heard from it meanwhile).
      cmd.sortRange(view, id, { start: { row: 0, col: 0 }, end: { row: ROWS - 1, col: 1 } }, [{ col: 1 }])
      expect(await client.barrier()).toBe(true)
      expect(hung[0]).toBe(true)
      expect(hung.at(-1)).toBe(false)
      expect(client.dead).toBeNull()
    } finally {
      HANG_MS.value = prev
    }
  })

  it('#4 a no-op edit leaves no echo behind to mask a later value', async () => {
    host = await startRealHost()
    const { client } = host
    const view = client.view
    const id = view.sheets[0].id
    client.setViewport(id, 0, 40, 0, 10)
    cmd.setCellInput(view, id, 0, 0, '1')
    expect(await client.barrier()).toBe(true)
    cmd.setCellInput(view, id, 0, 0, '01') // same value: the host changes nothing
    cmd.setCellInput(view, id, 0, 0, '2')
    expect(await client.barrier()).toBe(true)
    await until(() => view.getSheet(id)!.getValue(0, 0) === 2, 5_000, 'A1 shows 2')
    // Stays correct once every tile has settled (no stale echo re-applied).
    await new Promise((r) => setTimeout(r, 200))
    expect(view.getSheet(id)!.getValue(0, 0)).toBe(2)
    const back = await client.query<unknown[]>('rowValues', { sheetId: id, row: 0, c1: 0, c2: 0 }).catch(() => null)
    if (back) expect(back[0]).toBe(2)
  })

  it('#5 a Claude tool queued behind a long sort honours cancel and deadline', async () => {
    const ROWS = 100_000
    host = await startRealHost()
    const { client } = host
    await client.load('xlsx', await numberedXlsx(ROWS), { name: 'Big.xlsx' })
    const view = client.view
    const id = view.sheets[0].id
    const ctx = { sheetId: id, selection: { active: { row: 0, col: 0 }, ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }] } }
    const sortAll = () => cmd.sortRange(view, id, { start: { row: 0, col: 0 }, end: { row: ROWS - 1, col: 1 } }, [{ col: 1 }])
    // 1) cancelled while it waits behind the sort
    sortAll()
    const cancelledCall = client.tool('write_range', { range: 'E1', values: [['WRITTEN']] }, true, ctx, { requestId: 'req-cancel', deadline: Date.now() + 60_000 })
    expect(client.cancelTool('req-cancel')).toBe(true)
    await expect(cancelledCall).rejects.toThrow(/cancelled/i)
    // 2) expired while it waited
    sortAll()
    const expiredCall = client.tool('write_range', { range: 'E2', values: [['WRITTEN']] }, true, ctx, { requestId: 'req-expire', deadline: Date.now() + 1 })
    await expect(expiredCall).rejects.toThrow(/expired/i)
    // 3) and a live one still runs
    await client.tool('write_range', { range: 'E3', values: [['RAN']] }, true, ctx, { requestId: 'req-ok', deadline: Date.now() + 60_000 })
    expect(await client.barrier()).toBe(true)
    const vals = await client.query<unknown[][]>('rowValues', { sheetId: id, row: 0, c1: 4, c2: 4 }).catch(() => null)
    client.setViewport(id, 0, 40, 0, 10)
    await until(() => view.getSheet(id)!.getValue(2, 4) === 'RAN', 10_000, 'E3 written')
    expect(view.getSheet(id)!.getValue(0, 4)).toBeNull()
    expect(view.getSheet(id)!.getValue(1, 4)).toBeNull()
    void vals
  })

  it('#7 a chart is laid out from the whole block, and partial hydration is never used to decide', async () => {
    host = await startRealHost()
    const { client } = host
    setHostClient(client)
    try {
      // Column A looks numeric in the first 1,500 rows and turns to text after: over the whole
      // block it is the category column (one series); a 1,024-row sample would make it a series.
      const src = new Workbook()
      const s0 = src.sheets[0]
      src.withoutHistory(() => {
        src.setCell(s0.id, 0, 0, { value: 'Item' }); src.setCell(s0.id, 0, 1, { value: 'Value' })
        for (let r = 1; r <= 2000; r++) { src.setCell(s0.id, r, 0, { value: r < 1500 ? r : `item ${r}` }); src.setCell(s0.id, r, 1, { value: r * 2 }) }
      })
      await client.load('xlsx', await exportXlsx(src), { name: 'Chart.xlsx' })
      const view = client.view
      const id = view.sheets[0].id
      useDoc.getState().setWorkbook(view, null)
      const range = { start: { row: 0, col: 0 }, end: { row: 2000, col: 1 } }
      const full = await client.query<{ series: unknown[] }>('chartFromRange', { sheetId: id, range, type: 'column' })
      // The sample a bounded hydration would have read decides differently (the reviewer's 2 vs 1).
      const release = await client.hydrate(id, { start: range.start, end: { row: 1023, col: 1 } })
      const sampled = chartFromRange(view, view.getSheet(id)!, { start: range.start, end: { row: 1023, col: 1 } }, 'column')
      release()
      expect(full.series.length).toBe(1)
      expect(sampled.series.length).toBe(2)
      // insertChart persists the whole-block layout.
      insertChart({ range, type: 'column' })
      await until(() => (view.getSheet(id)!.props.charts?.length ?? 0) === 1, 10_000, 'chart inserted')
      expect(view.getSheet(id)!.props.charts[0].series.length).toBe(full.series.length)
      // A range too big to hydrate is refused, never read as blanks.
      await expect(withRanges(view, id, [{ start: { row: 0, col: 0 }, end: { row: 199_999, col: 40 } }], () => 'ran')).rejects.toThrow(/too large/)
    } finally {
      setHostClient(null)
    }
  })

  it('#10 annotations mirror past 5,000 with keyed deltas, removals included', async () => {
    host = await startRealHost()
    const { client } = host
    const view = client.view
    const id = view.sheets[0].id
    view.transact('notes', () => { for (let r = 0; r < 6000; r++) view.setComment(id, r, 0, { text: `n${r}` }) })
    expect(await client.barrier()).toBe(true)
    const sheet = () => view.getSheet(id)!
    expect(sheet().comments.size).toBe(6000)
    view.transact('edit', () => { view.setComment(id, 10, 0, { text: 'changed' }); view.setComment(id, 20, 0, undefined); view.setHyperlink(id, 30, 1, { target: 'https://example.com' }) })
    expect(await client.barrier()).toBe(true)
    expect(sheet().comments.size).toBe(5999)
    expect(sheet().comments.get(cellKeyOf(10, 0))?.text).toBe('changed')
    expect([...sheet().comments.keys()].includes(cellKeyOf(20, 0))).toBe(false)
    expect(sheet().hyperlinks.get(cellKeyOf(30, 1))?.target).toBe('https://example.com')
  })

  it('#11 known mutating commands are recorded without a preflight on the replica', async () => {
    const ROWS = 100_000
    host = await startRealHost()
    const { client } = host
    await client.load('xlsx', await numberedXlsx(ROWS), { name: 'Big.xlsx' })
    const view = client.view
    const id = view.sheets[0].id
    const t0 = performance.now()
    cmd.sortRange(view, id, { start: { row: 0, col: 0 }, end: { row: ROWS - 1, col: 1 } }, [{ col: 0, descending: true }])
    const ms = performance.now() - t0
    expect(client.pendingEdits).toBe(1)
    expect(ms).toBeLessThan(25) // no document-sized work on this thread
    expect(await client.barrier()).toBe(true)
    client.setViewport(id, 0, 40, 0, 10)
    await until(() => view.getSheet(id)!.getValue(0, 0) === ROWS - 1, 10_000, 'sorted')
  })

  it('#12 a late reply does not override navigation made after the request', async () => {
    host = await startRealHost()
    const { client } = host
    setHostClient(client)
    try {
      const view = client.view
      useDoc.getState().setWorkbook(view, null)
      const first = view.sheets[0].id
      // Insert Sheet, then the user moves on before the reply arrives.
      const done = runDocOp('addSheet')
      const moved = { active: { row: 5, col: 5 }, ranges: [{ start: { row: 5, col: 5 }, end: { row: 5, col: 5 } }] }
      useDoc.getState().setSelection(moved)
      await done
      expect(view.sheets.length).toBe(2)
      expect(useDoc.getState().activeSheetId).toBe(first)
      expect(useDoc.getState().selection).toBe(moved)
      // Without navigation in between, the reply moves to the new sheet as before.
      await runDocOp('addSheet')
      expect(view.sheets.length).toBe(3)
      expect(useDoc.getState().activeSheetId).toBe(view.sheets[view.sheets.length - 1].id)
    } finally {
      setHostClient(null)
    }
  })

  it('quit gate: no host mutation is admitted or sent while a quit is pending (except quit work)', async () => {
    host = await startRealHost()
    const { client } = host
    const view = client.view
    const id = view.sheets[0].id
    client.setViewport(id, 0, 40, 0, 10)
    // Drive the real gate through its preload API (as main does).
    let signal: (v: boolean) => void = () => {}
    const g = globalThis as { window?: unknown }
    const hadWindow = 'window' in g
    g.window = { api: { app: { onQuitPending: (cb: (v: boolean) => void) => { signal = cb; return () => {} }, getQuitPending: async () => false } }, addEventListener() {}, removeEventListener() {} }
    const dispose = installQuitGate()
    try {
      cmd.setCellInput(view, id, 0, 0, 'before')
      expect(await client.barrier()).toBe(true)
      signal(true)
      expect(isQuitPending()).toBe(true)
      // Admission: the command queue and Undo refuse.
      expect(() => cmd.setCellInput(view, id, 1, 0, 'during quit')).toThrow(/quit confirmation/)
      expect(view.undo()).toBe(false)
      // Execution: anything already on its way (a Claude tool, an op) is refused before it reaches the host.
      await expect(client.tool('write_range', { range: 'C1', values: [['x']] }, true)).rejects.toThrow(/quit confirmation/)
      await expect(client.op('addSheet')).rejects.toThrow(/quit confirmation/)
      // Main's dirty-query/save handshake may still commit the editor's draft.
      await withQuitWork(() => cmd.setCellInput(view, id, 2, 0, 'draft'))
      expect(await client.barrier()).toBe(true)
      signal(false)
      cmd.setCellInput(view, id, 3, 0, 'after')
      expect(await client.barrier()).toBe(true)
      await until(() => view.getSheet(id)!.getValue(3, 0) === 'after', 5_000, 'after')
      const sheet = view.getSheet(id)!
      expect(sheet.getValue(0, 0)).toBe('before')
      expect(sheet.getValue(1, 0)).toBeNull()
      expect(sheet.getValue(2, 0)).toBe('draft')
      expect(sheet.getValue(0, 2)).toBeNull()
      expect(view.sheets.length).toBe(1)
    } finally {
      dispose()
      if (!hadWindow) delete g.window
    }
  })
})
