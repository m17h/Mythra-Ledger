/**
 * AutoRecover with the DocumentHost (run with CELLAR_DOCHOST=1): the worker journals its own
 * change sets with core/io/journal.ts and takes snapshots from its SaveMirror; the UI only moves
 * text and snapshot requests. Same end-to-end checks as journal-flow.test.ts, through the
 * production wiring (doc change hook), then "crash" and recover through the real RecoveryStore.
 */
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { mkdtemp, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { Workbook } from '@core/model/workbook'
import { cmd } from '../host/cmd'
import { createEngine } from '@core/engine'
import { exportXlsx, importXlsx } from '@core/io/xlsx'
import { workbookSnapshot, firstDifference } from '@core/io/fast/snapshot'
import { applyJournal, decodeJournal, JOURNAL_BUFFER_CHARS, JOURNAL_MAX_CELLS } from '@core/io/journal'
import { RecoveryStore } from '../../../main/recovery/store'
import { HostState, runHostSave } from '../../../main/io/ioHost/hostCore'
import { validRendererSave } from '../../../main/io/ioHost/protocol'
import { onDocChange, useDoc } from '../state/doc'
import { docHostEnabled } from '../host/flag'
import { hostClient } from '../host/current'
import { flushJournal, journalNeedsSnapshot, loadRecovered, noteDirtyTransition, recordChange, recoveryIdle, saveRecoveryNow, setRecoveryBridgeForTest, type RecoveryBridge } from './autorecover'

let dir = ''
beforeEach(async () => { dir = await mkdtemp(join(tmpdir(), 'cellar-arh-')) })
afterEach(async () => { setRecoveryBridgeForTest(null); hostClient()?.journal('disable'); await rm(dir, { recursive: true, force: true }) })

function bridgeFor(store: RecoveryStore, id: string, state: HostState): RecoveryBridge & { calls: string[]; sizes: number[] } {
  const calls: string[] = [], sizes: number[] = []
  const info = (m: { path: string | null; title: string }) => ({ id, sessionId: 's', path: m.path, title: m.title, savedAt: Date.now() })
  return {
    calls, sizes,
    save: async () => { calls.push('save'); return { savedAt: 1 } },
    clear: async () => { calls.push('clear'); await store.remove(id) },
    read: async () => store.readWithJournal(id),
    adopt: async () => { calls.push('adopt') },
    saveHost: async (request, meta) => {
      calls.push('snapshot')
      const valid = validRendererSave(request)
      await store.saveSnapshot(info(meta), path => runHostSave({ ...valid, path }, state).then(() => {}))
      return { savedAt: Date.now() }
    },
    journal: async (text, meta, fileBase) => { calls.push(fileBase ? 'journal:file' : 'journal'); sizes.push(text.length); await store.appendJournal(info(meta), text, fileBase ? { fileBase } : undefined); return { savedAt: 1 } }
  }
}

/** The production wiring of startAutoRecover (without its timers). */
function wire(): () => void {
  hostClient()!.journal('enable')
  const off = onDocChange(recordChange)
  let wasDirty = false
  const unsub = useDoc.subscribe(st => { if (st.dirty && !wasDirty) noteDirtyTransition(st.workbook, st.filePath); wasDirty = st.dirty })
  return () => { off(); unsub() }
}

const cells = (w: Workbook) => workbookSnapshot(w).sheets.map((x: { name: string; cells: unknown; comments: unknown }) => ({ name: x.name, cells: x.cells, comments: x.comments }))

describe.runIf(docHostEnabled())('AutoRecover on the DocumentHost', () => {
  it('journals onto the saved file, snapshots on structural change, and recovers exactly', async () => {
    const store = new RecoveryStore(join(dir, 'AutoRecover'))
    const bridge = bridgeFor(store, 'h1', new HostState())
    setRecoveryBridgeForTest(bridge)
    const wb = new Workbook()
    createEngine(wb)
    const s = wb.sheets[0]
    cmd.setRangeInputs(wb, s.id, { row: 0, col: 0 }, [['1', '2'], ['3', '=A1+A2']])
    const file = join(dir, 'Book.xlsx')
    await writeFile(file, await exportXlsx(wb))
    useDoc.getState().setWorkbook(wb, file)
    // The document is now the host's; the UI holds its replica.
    expect(useDoc.getState().workbook).not.toBe(wb)
    const unwire = wire()
    try {
      const view = useDoc.getState().workbook
      cmd.setCellInput(view, s.id, 0, 0, '10')
      cmd.setCellInput(view, s.id, 5, 2, 'hello')
      view.transact('note', () => view.setComment(s.id, 5, 2, { text: 'n' }))
      await flushJournal()
      expect(bridge.calls).toEqual(['journal:file'])
      cmd.addSheet(view, 'Extra')
      expect(journalNeedsSnapshot()).toBe(true)
      await saveRecoveryNow(true)
      expect(bridge.calls).toEqual(['journal:file', 'snapshot'])
      cmd.setCellInput(view, s.id, 7, 0, '=SUM(A1:A2)')
      cmd.setCellInput(view, wb.sheets[1].id, 0, 0, 'on extra')
      await flushJournal()
      await recoveryIdle()
      expect(bridge.calls).toEqual(['journal:file', 'snapshot', 'journal'])
    } finally { unwire() }
    const { bytes, journal } = await store.readWithJournal('h1')
    const back = await importXlsx(bytes)
    applyJournal(back, decodeJournal(journal))
    createEngine(back)
    const a = await importXlsx(await exportXlsx(back)), b = await importXlsx(await exportXlsx(wb))
    expect(firstDifference(cells(a), cells(b))).toBeNull()
    // Recovering loads and replays on the host, unsaved, owning the entry.
    bridge.calls.length = 0
    await loadRecovered('h1')
    expect(bridge.calls).toEqual(['adopt'])
    expect(useDoc.getState().dirty).toBe(true)
    expect(useDoc.getState().workbook.sheets[0].getValue(7, 0)).toBe(13)
    expect(useDoc.getState().workbook.sheets[1].getValue(0, 0)).toBe('on extra')
  })

  it('snapshots instead of journaling a sort over a big table, and recovers exactly', async () => {
    const store = new RecoveryStore(join(dir, 'AutoRecover'))
    const bridge = bridgeFor(store, 'h4', new HostState())
    setRecoveryBridgeForTest(bridge)
    const wb = new Workbook()
    createEngine(wb)
    const s = wb.sheets[0]
    const rows = JOURNAL_MAX_CELLS + 100
    cmd.setRangeInputs(wb, s.id, { row: 0, col: 0 }, Array.from({ length: rows }, (_, r) => [String((r * 7919) % 1000), `=A${r + 1}*2`]))
    const file = join(dir, 'Big.xlsx')
    await writeFile(file, await exportXlsx(wb))
    useDoc.getState().setWorkbook(wb, file)
    const unwire = wire()
    try {
      const view = useDoc.getState().workbook
      cmd.setCellInput(view, s.id, 0, 3, 'before')
      await flushJournal()
      expect(bridge.calls).toEqual(['journal:file'])
      cmd.sortRange(view, s.id, { start: { row: 0, col: 0 }, end: { row: rows - 1, col: 1 } }, [{ col: 0, descending: true }] as never)
      expect(journalNeedsSnapshot()).toBe(true)
      await flushJournal()
      await saveRecoveryNow(true)
      expect(bridge.calls).toEqual(['journal:file', 'snapshot'])
      view.undo()
      expect(journalNeedsSnapshot()).toBe(true)
      await saveRecoveryNow(true)
      cmd.setCellInput(view, s.id, 1, 3, 'after')
      await flushJournal()
      await recoveryIdle()
      expect(bridge.calls).toEqual(['journal:file', 'snapshot', 'snapshot', 'journal'])
      expect(Math.max(...bridge.sizes)).toBeLessThan(JOURNAL_BUFFER_CHARS)
    } finally { unwire() }
    const { bytes, journal: text } = await store.readWithJournal('h4')
    const back = await importXlsx(bytes)
    applyJournal(back, decodeJournal(text))
    createEngine(back)
    const values = (w: Workbook) => workbookSnapshot(w).sheets.map((x: { cells: unknown }) => x.cells)
    expect(firstDifference(values(back), values(wb))).toBeNull()
  }, 60_000)
})
