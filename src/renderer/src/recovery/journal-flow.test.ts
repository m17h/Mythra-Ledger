/**
 * AutoRecover with the io-host bridge, end to end in-process: journal onto the saved file,
 * structural change -> incremental host snapshot, then "crash" and recover through the real
 * RecoveryStore (journal replay; file base verified by hash).
 */
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { mkdtemp, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { Workbook } from '@core/model/workbook'
import * as cmd from '@core/commands'
import { createEngine } from '@core/engine'
import { exportXlsx, importXlsx } from '@core/io/xlsx'
import { workbookSnapshot, firstDifference } from '@core/io/fast/snapshot'
import { RecoveryStore } from '../../../main/recovery/store'
import { HostState, runHostSave } from '../../../main/io/ioHost/hostCore'
import { validRendererSave } from '../../../main/io/ioHost/protocol'
import { useDoc } from '../state/doc'
import { setOpenState } from '../files/loadingState'
import { docHostEnabled } from '../host/flag'
import { JOURNAL_BUFFER_CHARS, JOURNAL_MAX_BATCH_CHARS, JOURNAL_MAX_CELLS } from '@core/io/journal'
import { flushJournal, journalNeedsSnapshot, noteDirtyTransition, recordChange, recoveryIdle, saveRecoveryNow, setRecoveryBridgeForTest, type RecoveryBridge } from './autorecover'

let dir = ''
beforeEach(async () => { dir = await mkdtemp(join(tmpdir(), 'cellar-ar-')) })
afterEach(async () => { setRecoveryBridgeForTest(null); await rm(dir, { recursive: true, force: true }) })

function bridgeFor(store: RecoveryStore, id: string, state: HostState): RecoveryBridge & { calls: string[] } {
  const calls: string[] = []
  const info = (m: { path: string | null; title: string }) => ({ id, sessionId: 's', path: m.path, title: m.title, savedAt: Date.now() })
  return {
    calls,
    save: async () => { calls.push('save'); return { savedAt: 1 } },
    clear: async () => { calls.push('clear'); await store.remove(id) },
    read: async () => store.readWithJournal(id),
    adopt: async () => {},
    saveHost: async (request, meta) => {
      calls.push('snapshot')
      const valid = validRendererSave(request)
      await store.saveSnapshot(info(meta), path => runHostSave({ ...valid, path }, state).then(() => {}))
      return { savedAt: Date.now() }
    },
    journal: async (text, meta, fileBase) => { calls.push(fileBase ? 'journal:file' : 'journal'); await store.appendJournal(info(meta), text, fileBase ? { fileBase } : undefined); return { savedAt: 1 } }
  }
}

describe('AutoRecover journal + io-host snapshots', () => {
  // These wire recordChange to a raw Workbook (the in-renderer path); journal-flow.host.test.ts
  // covers the DocumentHost (CELLAR_DOCHOST=1) through the production wiring.
  it.skipIf(docHostEnabled())('journals onto the saved file, snapshots on structural change, and recovers exactly', async () => {
    const store = new RecoveryStore(join(dir, 'AutoRecover'))
    const bridge = bridgeFor(store, 'w1', new HostState())
    setRecoveryBridgeForTest(bridge)
    // A saved workbook on disk.
    const wb = new Workbook()
    createEngine(wb)
    const s = wb.sheets[0]
    cmd.setRangeInputs(wb, s.id, { row: 0, col: 0 }, [['1', '2'], ['3', '=A1+A2']])
    const file = join(dir, 'Book.xlsx')
    await writeFile(file, await exportXlsx(wb))
    useDoc.getState().setWorkbook(wb, file)
    const off = wb.on(cs => recordChange(cs, wb))
    let wasDirty = false
    const unsub = useDoc.subscribe(st => { if (st.dirty && !wasDirty) noteDirtyTransition(st.workbook, st.filePath); wasDirty = st.dirty })
    // Edits: journaled onto the file (no snapshot).
    cmd.setCellInput(wb, s.id, 0, 0, '10')
    cmd.setCellInput(wb, s.id, 5, 2, 'hello')
    wb.transact('note', () => wb.setComment(s.id, 5, 2, { text: 'n' }))
    await flushJournal()
    expect(bridge.calls).toEqual(['journal:file'])
    // Structural change: the journal needs a fresh base.
    cmd.addSheet(wb, 'Extra')
    expect(journalNeedsSnapshot()).toBe(true)
    await saveRecoveryNow(true)
    expect(bridge.calls).toEqual(['journal:file', 'snapshot'])
    cmd.setCellInput(wb, s.id, 7, 0, '=SUM(A1:A2)')
    cmd.setCellInput(wb, wb.sheets[1].id, 0, 0, 'on extra')
    await flushJournal()
    await recoveryIdle()
    expect(bridge.calls).toEqual(['journal:file', 'snapshot', 'journal'])
    off(); unsub()
    // "Crash": recover from the store.
    const { bytes, journal } = await store.readWithJournal('w1')
    const { applyJournal, decodeJournal } = await import('@core/io/journal')
    const back = await importXlsx(bytes)
    applyJournal(back, decodeJournal(journal))
    createEngine(back)
    const a = await importXlsx(await exportXlsx(back)), b = await importXlsx(await exportXlsx(wb))
    const cells = (w: Workbook) => workbookSnapshot(w).sheets.map((x: any) => ({ name: x.name, cells: x.cells, comments: x.comments }))
    expect(firstDifference(cells(a), cells(b))).toBeNull()
  })

  it('ignores a workbook that is still opening (its loads are not edits)', async () => {
    const store = new RecoveryStore(join(dir, 'AutoRecover'))
    const bridge = bridgeFor(store, 'w3', new HostState())
    setRecoveryBridgeForTest(bridge)
    const wb = new Workbook()
    createEngine(wb)
    const s = wb.sheets[0]
    useDoc.getState().setWorkbook(wb, join(dir, 'Opening.xlsx'))
    const off = wb.on(cs => recordChange(cs, wb))
    setOpenState({ progress: 0.5, name: 'Opening.xlsx' })
    try {
      // The progressive importer's loads move the history token, so the store reports it dirty.
      cmd.setRangeInputs(wb, s.id, { row: 0, col: 0 }, [['1', '2']])
      cmd.addSheet(wb, 'Streamed')
      expect(useDoc.getState().dirty).toBe(true)
      expect(journalNeedsSnapshot()).toBe(false)
      await flushJournal()
      await recoveryIdle()
      expect(bridge.calls).toEqual([])
    } finally {
      setOpenState({ progress: null, name: null })
      off()
    }
  })

  // Regression (DocumentHost harness, flag off): "Invalid journal batch" from main. A sort over a
  // 200k-row table journaled every moved cell (~45 chars each, ~180 MB), over main's 64 MB cap.
  it.skipIf(docHostEnabled())('snapshots instead of journaling a sort/fill over a big table, and recovers exactly', async () => {
    const store = new RecoveryStore(join(dir, 'AutoRecover'))
    const bridge = bridgeFor(store, 'w4', new HostState())
    const sizes: number[] = []
    const journal = bridge.journal!
    bridge.journal = async (text, meta, fileBase) => { sizes.push(text.length); return journal(text, meta, fileBase) }
    setRecoveryBridgeForTest(bridge)
    const wb = new Workbook()
    createEngine(wb)
    const s = wb.sheets[0]
    const rows = JOURNAL_MAX_CELLS + 100
    cmd.setRangeInputs(wb, s.id, { row: 0, col: 0 }, Array.from({ length: rows }, (_, r) => [String((r * 7919) % 1000), `=A${r + 1}*2`]))
    const file = join(dir, 'Big.xlsx')
    await writeFile(file, await exportXlsx(wb))
    useDoc.getState().setWorkbook(wb, file)
    const off = wb.on(cs => recordChange(cs, wb))
    let wasDirty = false
    const unsub = useDoc.subscribe(st => { if (st.dirty && !wasDirty) noteDirtyTransition(st.workbook, st.filePath); wasDirty = st.dirty })
    try {
      cmd.setCellInput(wb, s.id, 0, 3, 'before')
      await flushJournal()
      expect(bridge.calls).toEqual(['journal:file'])
      // The harness shape: sort the whole table (and undo it) while the journal is live.
      cmd.sortRange(wb, s.id, { start: { row: 0, col: 0 }, end: { row: rows - 1, col: 1 } }, [{ col: 0, descending: true }] as never)
      expect(journalNeedsSnapshot()).toBe(true)
      await flushJournal()
      await saveRecoveryNow(true)
      expect(bridge.calls).toEqual(['journal:file', 'snapshot'])
      wb.undo()
      expect(journalNeedsSnapshot()).toBe(true)
      await saveRecoveryNow(true)
      cmd.setCellInput(wb, s.id, 1, 3, 'after')
      await flushJournal()
      await recoveryIdle()
      expect(bridge.calls).toEqual(['journal:file', 'snapshot', 'snapshot', 'journal'])
      expect(Math.max(...sizes)).toBeLessThan(JOURNAL_BUFFER_CHARS)
    } finally { off(); unsub() }
    const { bytes, journal: text } = await store.readWithJournal('w4')
    const { applyJournal, decodeJournal } = await import('@core/io/journal')
    const back = await importXlsx(bytes)
    applyJournal(back, decodeJournal(text))
    createEngine(back)
    const cells = (w: Workbook) => workbookSnapshot(w).sheets.map((x: any) => x.cells)
    expect(firstDifference(cells(back), cells(wb))).toBeNull()
  }, 60_000) // 50k-row table, two snapshots and a full recovery (~1.5 s alone, more under suite load)

  it('main rejects an over-long batch with its size (validator unchanged in meaning)', async () => {
    const store = new RecoveryStore(join(dir, 'AutoRecover'))
    const info = { id: 'w5', sessionId: 's', path: null, title: 'T', savedAt: 1 }
    await expect(store.appendJournal(info, 'x'.repeat(JOURNAL_MAX_BATCH_CHARS + 1))).rejects.toThrow(/Invalid journal batch \(\d+ chars, limit \d+\)/)
  })

  for (const partial of [false, true]) it.skipIf(docHostEnabled())(`snapshots after a ${partial ? 'partial' : 'rejected'} journal append, restoring styles and all edits`, async () => {
    const store = new RecoveryStore(join(dir, 'AutoRecover'))
    const api = bridgeFor(store, 'append-failed', new HostState())
    const append = api.journal!
    const sent: string[] = []
    let fail = false
    api.journal = async (text, meta, base) => {
      sent.push(text)
      if (fail) {
        fail = false
        if (partial) await append(text.slice(0, Math.floor(text.length / 2)), meta, base)
        throw new Error('Injected append failure')
      }
      return append(text, meta, base)
    }
    setRecoveryBridgeForTest(api)
    const wb = new Workbook(), sheet = wb.sheets[0]
    const file = join(dir, 'Book.xlsx')
    await writeFile(file, await exportXlsx(wb))
    useDoc.getState().setWorkbook(wb, file)
    noteDirtyTransition(wb, file)
    const off = wb.on(cs => recordChange(cs, wb))
    try {
      wb.setCell(sheet.id, 0, 0, { value: 1 })
      await flushJournal()
      const styleId = wb.styles.intern({ font: { bold: true } })
      fail = true
      wb.setCell(sheet.id, 0, 1, { value: 2, styleId })
      await expect(flushJournal()).rejects.toThrow('Injected append failure')
      expect(journalNeedsSnapshot()).toBe(true)
      wb.setCell(sheet.id, 0, 2, { value: 3, styleId })
      await flushJournal()
      expect(sent).toHaveLength(2) // never append behind a potentially torn record
      await saveRecoveryNow(true)
      wb.setCell(sheet.id, 0, 3, { value: 4, styleId })
      await flushJournal()
      expect(sent[2]).toContain('"t":"s"') // speculative style state was reset
      const { bytes, journal } = await store.readWithJournal('append-failed')
      const back = await importXlsx(bytes)
      const { applyJournal, decodeJournal } = await import('@core/io/journal')
      applyJournal(back, decodeJournal(journal))
      expect([0, 1, 2, 3].map(c => back.sheets[0].getValue(0, c))).toEqual([1, 2, 3, 4])
      for (const c of [1, 2, 3]) expect(back.styles.get(back.sheets[0].styleIdAt(0, c)).font?.bold).toBe(true)
    } finally { off() }
  })

  it('refuses to replay onto a file that changed since the journal started', async () => {
    const store = new RecoveryStore(join(dir, 'AutoRecover'))
    const file = join(dir, 'Book.xlsx')
    await writeFile(file, 'original')
    await store.appendJournal({ id: 'w2', sessionId: 's', path: file, title: 'Book.xlsx', savedAt: 1 }, '{"t":"c","s":"Sheet1","k":0,"v":1}\n', { fileBase: file })
    expect((await store.list()).map(e => e.id)).toEqual(['w2'])
    await writeFile(file, 'changed by someone else')
    await expect(store.readWithJournal('w2')).rejects.toThrow(/changed/)
  })
})
