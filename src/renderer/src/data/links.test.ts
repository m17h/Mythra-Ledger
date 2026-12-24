import { afterAll, beforeAll, beforeEach, describe, expect, it, vi } from 'vitest'
import * as cmd from '@core/commands'
import { createEngine } from '@core/engine'
import { exportXlsx, importXlsx } from '@core/io/xlsx'
import { Workbook } from '@core/model/workbook'
import { covered, fileSource } from '../../../shared/dataSources'

/** The main process, as far as this window can tell: files by path, grants per document. */
const disk = new Map<string, Uint8Array>()
const reads: string[] = []
let granted = new Set<string>(), doc = '', saved: (path: string) => void = () => {}
const remembered = new Map<string, string[]>()
let pick: string | null = null
const api = {
  document: async (id: string, path: string | null) => { doc = id; granted = new Set(path ? remembered.get(path) : []); return [...granted] },
  allow: async (id: string, path: string | null, sources: string[]) => { if (id !== doc) throw new Error('gone'); for (const s of sources) granted.add(s); if (path) remembered.set(path, [...granted]) },
  pick: async () => pick,
  file: async (_id: string, path: string) => {
    if (!covered(granted, fileSource(path))) return { failure: 'refused', message: 'no' }
    reads.push(path)
    const bytes = disk.get(path)
    return bytes ? { ok: { path, bytes: bytes.slice(), modified: 0 } } : { failure: 'missing', message: `“${path}” was not found.` }
  },
  onSaved: (cb: typeof saved) => { saved = cb; return () => {} }
}

import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { hostFor } from '../host/current'
import { beginEdit, commitEdit } from '../editing/session'
import { enableContent, useAccess } from './access'
import { installLinks, updateLinks, useLinks, changeSource } from './links'
import { pickReference, readReferences } from './references'

/** Until nothing has been read for a while. */
const settle = async () => { for (let quiet = 0; quiet < 8; quiet = useLinks.getState().busy ? 0 : quiet + 1) await new Promise((r) => setTimeout(r, 4)) }
const sheet = () => useDoc.getState().workbook.sheets[0]
const value = (row: number, col = 0) => { const v = sheet().getValue(row, col); return v && typeof v === 'object' ? v.code : v }

async function bookBytes(cells: unknown[][], name = 'Sheet1'): Promise<Uint8Array> {
  const b = new Workbook()
  createEngine(b)
  if (name !== 'Sheet1') cmd.renameSheet(b, b.sheets[0].id, name)
  cmd.setRangeInputs(b, b.sheets[0].id, { row: 0, col: 0 }, cells as never)
  return exportXlsx(b)
}
/** Show a workbook as if it had been opened from `path`. */
async function show(wb: Workbook, path: string | null): Promise<void> {
  useDoc.getState().setWorkbook(wb, path)
  await settle()
}
async function type(row: number, col: number, text: string): Promise<void> {
  useDoc.getState().setSelection({ active: { row, col }, ranges: [{ start: { row, col }, end: { row, col } }] })
  beginEdit({ text })
  expect(await commitEdit(null)).toBe(true)
  await settle()
}

let off = () => {}
beforeAll(() => { vi.stubGlobal('window', Object.assign(new EventTarget(), { api: { data: api } })); off = installLinks() })
afterAll(() => { off(); vi.unstubAllGlobals() })
beforeEach(async () => {
  disk.clear(); reads.length = 0; remembered.clear(); pick = null
  disk.set('C:\\d\\prices.xlsx', await bookBytes([['Pear', 2], ['Fig', 4]]))
})
/** A file with a link, as it comes from someone else. */
async function linkedFile(): Promise<Workbook> {
  const wb = new Workbook()
  createEngine(wb)
  wb.folder = 'C:\\d\\'
  cmd.setRangeInputs(wb, wb.sheets[0].id, { row: 0, col: 0 }, [["='C:\\d\\[prices.xlsx]Sheet1'!B1"], ["=SUM('C:\\d\\[prices.xlsx]Sheet1'!B1:B2)"]])
  const old = new Workbook()
  createEngine(old)
  cmd.setRangeInputs(old, old.sheets[0].id, { row: 0, col: 0 }, [['Pear', 1], ['Fig', 1]])
  cmd.applyLinks(wb, [cmd.linkFrom(wb, 0, old, 'C:\\d\\prices.xlsx')])
  return importXlsx(await exportXlsx(wb))
}

describe('links to other workbooks in the window', () => {
  it('reads nothing when a workbook is opened, and everything it needs after Enable Content', async () => {
    await show(await linkedFile(), 'C:\\d\\report.xlsx')
    expect([value(0), value(1)]).toEqual([1, 2]) // the values of the file
    expect(reads).toEqual([])
    expect(useAccess.getState().blocked).toEqual(['file:C:\\d\\prices.xlsx'])
    expect(useLinks.getState().ask).toEqual([])
    await enableContent()
    await settle()
    expect(reads).toEqual(['C:\\d\\prices.xlsx'])
    expect([value(0), value(1)]).toEqual([2, 6])
    expect(useAccess.getState().blocked).toEqual([])
    // one step of its own, and the file is trusted the next time: then only the question is left
    useDoc.getState().workbook.undo()
    expect(value(1)).toBe(2)
    reads.length = 0
    await show(await linkedFile(), 'C:\\d\\report.xlsx')
    expect([useAccess.getState().blocked, useLinks.getState().ask, reads]).toEqual([[], [0], []])
    // another file with the same link is not
    await show(await linkedFile(), 'C:\\d\\other.xlsx')
    expect(useAccess.getState().blocked).toHaveLength(1)
    expect(useLinks.getState().ask).toEqual([])
  })
  it('honours the startup prompt, but never before the user allowed it', async () => {
    const always = async () => { const wb = await linkedFile(); cmd.setLinkUpdates(wb, 'always'); return importXlsx(await exportXlsx(wb)) }
    await show(await always(), 'C:\\d\\a.xlsx')
    expect(reads).toEqual([])
    expect(useAccess.getState().blocked).toHaveLength(1)
    remembered.set('C:\\d\\a.xlsx', ['file:C:\\d\\prices.xlsx'])
    await show(await always(), 'C:\\d\\a.xlsx')
    expect(value(1)).toBe(6)
  })
  it('reads what the user types, in the same undo step', async () => {
    await show(new Workbook(), 'C:\\d\\mine.xlsx')
    await type(0, 0, '=SUM([prices.xlsx]Sheet1!B1:B2)*10')
    expect(value(0)).toBe(60)
    expect(useAccess.getState().blocked).toEqual([])
    await type(1, 0, '=[prices.xlsx]Sheet1!A2')
    expect(value(1)).toBe('Fig')
    useDoc.getState().workbook.undo()
    useDoc.getState().workbook.undo()
    expect([value(0), value(1), useDoc.getState().workbook.links.length, useDoc.getState().workbook.canUndo]).toEqual([null, null, 0, false])
  })
  it('does not take what others write into the document for typed text', async () => {
    await show(new Workbook(), 'C:\\d\\mine.xlsx')
    const wb = useDoc.getState().workbook
    const run = () => cmd.setCellInput(wb, wb.sheets[0].id, 0, 0, "='\\\\evil\\share\\[x.xlsx]Sheet1'!A1", { origin: 'claude' })
    const host = hostFor(wb)
    if (host) await host.query('sheetLines', wb.sheets[0].id) // (the in-process host shares the workbook with commands below)
    if (host) { const { cmd: hosted } = await import('../host/cmd'); hosted.setCellInput(wb, wb.sheets[0].id, 0, 0, "='\\\\evil\\share\\[x.xlsx]Sheet1'!A1", { origin: 'claude' }) } else run()
    await settle()
    expect(reads).toEqual([])
    expect(value(0)).toBe('#REF!')
    expect(useAccess.getState().blocked).toEqual(['file:\\\\evil\\share\\x.xlsx'])
    // Editing that cell and pressing Enter does not allow it either.
    await type(0, 0, "='\\\\evil\\share\\[x.xlsx]Sheet1'!A1+1")
    expect(reads).toEqual([])
    expect(useAccess.getState().blocked).toEqual(['file:\\\\evil\\share\\x.xlsx'])
  })
  it('asks for a typed workbook it cannot find', async () => {
    await show(new Workbook(), 'C:\\d\\mine.xlsx')
    pick = 'C:\\d\\prices.xlsx'
    await type(0, 0, '=[prise.xlsx]Sheet1!B2')
    const d = useUi.getState().dialog
    expect(d).toMatchObject({ type: 'message', message: expect.stringContaining('prise.xlsx') })
    ;(d as { onResult: (b: string) => void }).onResult('Choose Workbook…')
    useUi.getState().closeDialog()
    await settle()
    expect(value(0)).toBe(4)
    expect(useDoc.getState().workbook.links.map((l) => l.path)).toEqual(['C:\\d\\prices.xlsx'])
  })
  it('follows files saved in other windows, and says why an update failed', async () => {
    await show(await linkedFile(), 'C:\\d\\report.xlsx')
    saved('C:\\D\\Prices.xlsx')
    await settle()
    expect(reads).toEqual([]) // not allowed
    await enableContent()
    await settle()
    disk.set('C:\\d\\prices.xlsx', await bookBytes([['Pear', 50]]))
    saved('C:\\D\\Prices.xlsx')
    await settle()
    expect(value(1)).toBe(50)
    disk.set('C:\\d\\prices.xlsx', await bookBytes([['x']], 'Renamed'))
    await updateLinks(useDoc.getState().workbook, [0])
    expect(value(1)).toBe('#REF!')
    expect(Object.values(useLinks.getState().status)).toEqual(['Error: Sheet not found: Sheet1'])
    disk.delete('C:\\d\\prices.xlsx')
    expect((await updateLinks(useDoc.getState().workbook, [0])).failed).toMatchObject([{ failure: 'missing' }])
    expect(value(1)).toBe('#REF!')
    disk.set('C:\\d\\new.xlsx', await bookBytes([['Pear', 7], ['Fig', 7]]))
    pick = 'C:\\d\\new.xlsx'
    expect(await changeSource(useDoc.getState().workbook, 0)).toBe(true)
    expect(value(1)).toBe(14)
  })
  it('consolidates cells of other workbooks', async () => {
    await show(new Workbook(), 'C:\\d\\mine.xlsx')
    pick = 'C:\\d\\prices.xlsx'
    const start = await pickReference(), wb = useDoc.getState().workbook
    expect(start).toBe("'C:\\d\\[prices.xlsx]Sheet1'!")
    const refs = [`${start}$A$1:$B$2`], books = await readReferences(wb, refs)
    const { cmd: hosted } = await import('../host/cmd')
    hosted.consolidate(wb, wb.sheets[0].id, { row: 0, col: 0 }, { fn: 'sum', refs, leftLabels: true, books })
    expect([value(0), value(0, 1), value(1), value(1, 1)]).toEqual(['Pear', 2, 'Fig', 4])
    await expect(readReferences(wb, ["'C:\\d\\[prices.xlsx]Nope'!A1:B2"])).rejects.toThrow(/no sheet named/)
    hosted.consolidate(wb, wb.sheets[0].id, { row: 4, col: 0 }, { fn: 'sum', refs, leftLabels: true, link: true, books })
    await settle()
    expect(cmd.editText(sheet().getCell(4, 2), undefined, wb.links)).toBe("='C:\\d\\[prices.xlsx]Sheet1'!$B$1")
    expect([value(4, 2), value(5, 2), value(7, 2)]).toEqual([2, 2, 4])
  })
})
