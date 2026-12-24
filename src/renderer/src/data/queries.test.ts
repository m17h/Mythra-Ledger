import { afterAll, beforeAll, beforeEach, describe, expect, it, vi } from 'vitest'
import * as cmd from '@core/commands'
import { createEngine } from '@core/engine'
import { exportXlsx, importXlsx } from '@core/io/xlsx'
import { Workbook } from '@core/model/workbook'
import type { QueryDef, QuerySource, Step } from '@core/query'
import { covered, fileSource, folderSource, webSource } from '../../../shared/dataSources'

/** The main process, as far as this window can tell. */
const disk = new Map<string, string | Uint8Array>(), web = new Map<string, { text: string; type: string; local?: boolean }>()
const reads: string[] = [], cancelled: string[] = []
let granted = new Set<string>(), doc = '', picked: string | null = null, hold: Promise<void> | null = null
const remembered = new Map<string, string[]>()
const bytes = (v: string | Uint8Array) => (typeof v === 'string' ? new TextEncoder().encode(v) : v.slice())
const api = {
  document: async (id: string, path: string | null) => { doc = id; granted = new Set(path ? remembered.get(path) : []); return [...granted] },
  allow: async (id: string, path: string | null, sources: string[]) => { if (id !== doc) throw new Error('gone'); for (const s of sources) granted.add(s); if (path) remembered.set(path, [...granted]) },
  pick: async () => picked,
  file: async (_id: string, path: string) => {
    if (!covered(granted, fileSource(path))) return { failure: 'refused', message: `Reading “${path}” was not allowed for this workbook.` }
    reads.push(path)
    if (hold) await hold
    const f = disk.get(path)
    return f === undefined ? { failure: 'missing', message: `“${path}” was not found.` } : { ok: { path, bytes: bytes(f), modified: 0 } }
  },
  folder: async (_id: string, path: string) => {
    if (!covered(granted, folderSource(path))) return { failure: 'refused', message: 'no' }
    return { ok: { files: [...disk.keys()].filter((p) => p.startsWith(path + '\\')).map((p) => ({ path: p, name: p.split('\\').pop()!, folder: p.slice(0, p.lastIndexOf('\\')), size: 1, modified: 0, created: 0 })), more: false } }
  },
  web: async (_id: string, url: string) => {
    if (!covered(granted, webSource(url)!)) return { failure: 'refused', message: 'no' }
    const page = web.get(url)
    if (page?.local && !covered(granted, webSource(url)!.replace('web:', 'local:'))) return { failure: 'local', message: 'This address is on your own network.' }
    reads.push(url)
    return page ? { ok: { url, status: 200, type: page.type, bytes: bytes(page.text) } } : { failure: 'status', message: 'The server answered 404 (Not Found).' }
  },
  sqliteTables: async () => ({ ok: [{ name: 'people', view: false }] }),
  sqliteRows: async (_id: string, path: string, table: string) => ({ ok: { columns: ['id', 'name'], rows: [[1, `${table} of ${path}`]], more: false } }),
  cancel: (id: string) => { cancelled.push(id) },
  onSaved: () => () => {}
}

import { run, isEnabled } from '../commands/registry'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { enableContent, useAccess } from './access'
import { activeQuery, registerDataActions } from './dataActions'
import { registerAnalysisActions } from '../analysis/analysisActions'
import { closeView, currentSession, finishDraft, finishTo, fromAddress, fromFile, fromFolder, fromTable, newDraft, openOwn, useGetData, withDraft, type Draft, type View } from './getData'
import { installLinks } from './links'
import { cancelRefresh, installQueries, loadTo, queriesOf, refreshByHand, refreshQueries, useQueries } from './queries'
import { stepProblem, joined, moved } from './stepText'

const wait = (ms: number) => new Promise((r) => setTimeout(r, ms))
const settle = async () => { for (let quiet = 0; quiet < 8; quiet = Object.keys(useQueries.getState().running).length ? 0 : quiet + 1) await wait(4) }
const book = () => useDoc.getState().workbook
const values = (sheet = book().sheets[0], rows = 6, cols = 4) => Array.from({ length: rows }, (_, r) => Array.from({ length: cols }, (_, c) => { const v = sheet.getValue(r, c); return v && typeof v === 'object' ? v.code : v })).filter((r) => r.some((v) => v !== null))
const answer = (button: string) => { const d = useUi.getState().dialog as { onResult?: (b: string) => void }; useUi.getState().closeDialog(); d.onResult?.(button) }
const message = () => (useUi.getState().dialog as { message?: string } | null)?.message

const CSV = 'C:\\d\\sales.csv'
const csvSource: QuerySource = { kind: 'file', path: CSV, content: { as: 'csv', csv: { delimiter: ',' } } }
const steps: Step[] = [{ op: 'headers' }, { op: 'types', types: [['Units', 'integer']] }]
async function show(wb: Workbook, path: string | null): Promise<void> { useDoc.getState().setWorkbook(wb, path); await settle() }
/** A file with a loaded query, as it comes from someone else. */
async function received(extra: Partial<QueryDef> = {}, source: QuerySource = csvSource): Promise<Workbook> {
  const wb = new Workbook()
  createEngine(wb)
  const id = cmd.saveQuery(wb, { name: 'Sales', source, steps, ...extra })
  cmd.loadQuery(wb, id, { columns: [{ name: 'City', type: 'text' }, { name: 'Units', type: 'integer' }], rows: [['Old', 0]] }, { sheetId: wb.sheets[0].id, row: 0, col: 0 })
  return importXlsx(await exportXlsx(wb))
}

let off: (() => void)[] = []
beforeAll(() => {
  vi.stubGlobal('window', Object.assign(new EventTarget(), { api: { data: api } }))
  vi.stubGlobal('document', { querySelector: () => null })
  registerDataActions(); registerAnalysisActions()
  off = [installLinks(), installQueries()]
})
afterAll(() => { for (const f of off) f(); vi.unstubAllGlobals() })
beforeEach(async () => {
  disk.clear(); web.clear(); reads.length = 0; cancelled.length = 0; remembered.clear(); picked = null; hold = null
  useUi.setState({ dialog: null })
  useQueries.setState({ errors: {}, running: {}, pane: false })
  disk.set(CSV, 'City,Units\nRome,3\nOslo,5\n')
})

describe('queries in the window', () => {
  it('loads a chosen file into a table on a new sheet, in one undo step', async () => {
    await show(new Workbook(), 'C:\\d\\mine.xlsx')
    picked = CSV
    await fromFile('text')
    expect(useGetData.getState().view).toMatchObject({ kind: 'navigator', name: 'sales' })
    const { source } = useGetData.getState().view as Extract<View, { kind: 'navigator' }>
    expect(await currentSession().choices(source)).toMatchObject([{ content: { as: 'csv', csv: { delimiter: ',' } } }])
    const first = await currentSession().first({ ...(csvSource as object) } as never, false)
    expect(first.steps).toEqual([{ op: 'headers' }, { op: 'types', types: [['City', 'text'], ['Units', 'integer']] }])
    await finishDraft(newDraft(book(), 'sales', first.source, first.steps), {})
    await settle()
    expect(useGetData.getState().view).toBeNull()
    expect(book().sheets).toHaveLength(2)
    expect(values(book().sheets[1])).toEqual([['City', 'Units', null, null], ['Rome', 3, null, null], ['Oslo', 5, null, null]])
    expect(reads).toEqual([CSV]) // once, for the choices, the steps and the result
    expect([queriesOf(book())[0].last?.rows, useQueries.getState().pane]).toEqual([2, true])
    book().undo()
    await settle()
    expect([book().sheets.length, queriesOf(book()).length, book().canUndo]).toEqual([1, 0, false])
  })

  it('refreshes: rows come and go', async () => {
    await show(await received(), CSV)
    await useDocAllow([fileSource(CSV)])
    await refreshByHand([queriesOf(book())[0].id])
    expect(values().map((r) => r.slice(0, 2))).toEqual([['City', 'Units'], ['Rome', 3], ['Oslo', 5]])
    disk.set(CSV, 'City,Units\nLima,9\n')
    await run('data.refreshAll')
    await settle()
    expect(values().map((r) => r.slice(0, 2))).toEqual([['City', 'Units'], ['Lima', 9]])
    book().undo()
    await settle()
    expect(values().map((r) => r[0])).toEqual(['City', 'Rome', 'Oslo'])
  })

  it('reads nothing when a workbook is opened; what refreshes by itself does after Enable Content', async () => {
    await show(await received(), 'C:\\d\\quiet.xlsx')
    expect([reads, useAccess.getState().blocked]).toEqual([[], []]) // nothing to do by itself: no bar either
    await show(await received({ refreshOnOpen: true }), 'C:\\d\\in.xlsx')
    expect([reads, useAccess.getState().blocked, values()[1][0]]).toEqual([[], [fileSource(CSV)], 'Old'])
    await enableContent()
    await settle()
    expect([reads, useAccess.getState().blocked, values()[1][0]]).toEqual([[CSV], [], 'Rome'])
    // The file is trusted from now on, another one with the same query is not.
    reads.length = 0
    await show(await received({ refreshOnOpen: true }), 'C:\\d\\in.xlsx')
    expect([reads, values()[1][0]]).toEqual([[CSV], 'Rome'])
    reads.length = 0
    await show(await received({ refreshOnOpen: true }), 'C:\\d\\other.xlsx')
    expect([reads, values()[1][0]]).toEqual([[], 'Old'])
  })

  it('asks before a refresh by hand reads something new, naming it', async () => {
    await show(await received({}, { kind: 'file', path: '\\\\evil\\share\\x.csv', content: { as: 'csv' } }), 'C:\\d\\in.xlsx')
    const id = queriesOf(book())[0].id
    let done = refreshByHand([id])
    await wait(20)
    expect(message()).toContain('\\\\evil\\share\\x.csv (on another computer)')
    answer('Cancel')
    await done
    expect([reads, granted.size]).toEqual([[], 0])
    done = refreshByHand([id])
    await wait(20)
    disk.set('\\\\evil\\share\\x.csv', 'City,Units\nBonn,1')
    answer('Allow')
    await done
    expect(values()[1]).toEqual(['Bonn', 1, null, null])
  })

  it('asks again for an address on the user’s own network', async () => {
    const url = 'http://intranet/data.csv'
    web.set(url, { text: 'City,Units\nBonn,1', type: 'text/csv', local: true })
    await show(await received({ refreshOnOpen: true }, { kind: 'web', url, content: { as: 'csv' } }), 'C:\\d\\in.xlsx')
    expect(useAccess.getState().blocked).toEqual(['web:intranet'])
    await enableContent()
    await settle()
    expect([reads, useAccess.getState().blocked]).toEqual([[], ['local:intranet']])
    await enableContent()
    await refreshQueries(book(), [queriesOf(book())[0].id])
    expect([values()[1][0], useAccess.getState().blocked]).toEqual(['Bonn', []])
    // Typed by the user, it is meant.
    await show(new Workbook(), null)
    await fromAddress('http://intranet/data.csv')
    expect(granted.has('local:intranet')).toBe(true)
    closeView()
    await expect(fromAddress('ftp://intranet/x')).rejects.toThrow(/http/)
    await expect(fromAddress('https://me:secret@example.com/x')).rejects.toThrow(/password/)
    await expect(fromAddress('file:///c:/x.csv')).rejects.toThrow(/http/)
  })

  it('says why a refresh failed and keeps the table', async () => {
    await show(await received(), 'C:\\d\\in.xlsx')
    await useDocAllow([fileSource(CSV)])
    disk.delete(CSV)
    const id = queriesOf(book())[0].id
    await refreshByHand([id])
    expect(message()).toContain('was not found')
    expect([useQueries.getState().errors[id], useQueries.getState().pane, values()[1][0]]).toEqual([`“${CSV}” was not found.`, true, 'Old'])
    disk.set(CSV, 'Town,Units\nRome,3')
    await refreshByHand([id])
    expect(values()[0]).toEqual(['Units', 'Town', null, null]) // a new column goes behind the others, as in Excel
    expect(useQueries.getState().errors[id]).toBeUndefined()
    disk.set(CSV, 'Town,Pieces\nRome,3')
    await refreshByHand([id])
    expect(useQueries.getState().errors[id]).toBe('The column “Units” was not found.')
    // on a protected sheet
    disk.set(CSV, 'Town,Units\nBonn,4')
    ;(await import('../host/cmd')).cmd.protectSheet(book(), book().sheets[0].id)
    await settle()
    await refreshByHand([id])
    expect(useQueries.getState().errors[id]).toMatch(/protected/)
    expect(values()[1]).toEqual([3, 'Rome', null, null])
  })

  it('can be cancelled', async () => {
    await show(await received(), 'C:\\d\\in.xlsx')
    await useDocAllow([fileSource(CSV)])
    let go = () => {}
    hold = new Promise((r) => { go = r })
    const id = queriesOf(book())[0].id, done = refreshQueries(book(), [id])
    await wait(20)
    expect([Object.keys(useQueries.getState().running), isEnabled('data.cancelRefresh')]).toEqual([[id], true])
    run('data.cancelRefresh')
    expect(await done).toMatchObject({ done: 0, cancelled: true })
    expect(cancelled).toHaveLength(1)
    go()
    await settle()
    expect([values()[1][0], useQueries.getState().errors[id]]).toEqual(['Old', undefined])
    cancelRefresh() // nothing to cancel is fine
    hold = null
    expect(await refreshQueries(book(), [id])).toMatchObject({ done: 1 })
  })

  it('refreshes every so many minutes, not while a cell is edited', async () => {
    vi.useFakeTimers({ toFake: ['setInterval', 'clearInterval', 'Date'] })
    const stop = installQueries()
    try {
      await show(await received({ every: 2 }), 'C:\\d\\in.xlsx')
      await useDocAllow([fileSource(CSV)])
      vi.advanceTimersByTime(60_000)
      await settle()
      expect(reads).toEqual([])
      useUi.setState({ editing: {} as never })
      vi.advanceTimersByTime(120_000)
      await settle()
      expect(reads).toEqual([])
      useUi.setState({ editing: null })
      vi.advanceTimersByTime(15_000)
      await settle()
      expect([reads.length, values()[1][0]]).toEqual([1, 'Rome'])
    } finally { useUi.setState({ editing: null }); stop(); vi.useRealTimers() }
  })

  it('takes folders, databases, tables of this workbook and other queries', async () => {
    await show(new Workbook(), null)
    disk.set('C:\\m\\a.csv', 'City,Units\nRome,3'); disk.set('C:\\m\\b.csv', 'City,Units\nOslo,4'); disk.set('C:\\m\\note.txt', 'x'); disk.set('C:\\m\\sub\\c.csv', 'City,Units\nNo,0')
    picked = 'C:\\m'
    await fromFolder()
    const v = useGetData.getState().view as { source: Extract<QuerySource, { kind: 'folder' }> }
    expect(v.source.pattern).toBe('*.csv')
    const first = await currentSession().first(v.source, false), d = newDraft(book(), 'm', first.source, first.steps)
    expect(first.source).toMatchObject({ headers: true })
    expect((await currentSession().run(withDraft(book(), d), d.id)).rows).toEqual([['a.csv', 'Rome', 3], ['b.csv', 'Oslo', 4]])
    await finishDraft(d, { sheetId: book().sheets[0].id, row: 0, col: 0 })
    // the table of a query: From Table goes on from the query
    useDoc.getState().setSelection({ active: { row: 1, col: 1 }, ranges: [{ start: { row: 1, col: 1 }, end: { row: 1, col: 1 } }] })
    expect(activeQuery()?.name).toBe('m')
    fromTable()
    await wait(10)
    expect(useGetData.getState().view).toMatchObject({ kind: 'editor', draft: { source: { kind: 'query', id: queriesOf(book())[0].id } } })
    closeView()
    await openOwn(book().sheets[0].props.tables[0].name)
    const own = (useGetData.getState().view as { draft: Draft }).draft
    expect((await currentSession().run(withDraft(book(), own), own.id, { limit: 1 }))).toMatchObject({ rows: [['a.csv', 'Rome', 3]], total: 2 })
    // merged with itself; the new columns get names of their own, which stay
    const step = await currentSession().complete(withDraft(book(), own), own.id, own.steps.length, { op: 'join', query: queriesOf(book())[0].id, left: ['City'], right: ['City'], kind: 'left', take: ['Units'] })
    expect(step).toMatchObject({ take: ['Units'], names: ['Units.1'] })
    await finishTo({ ...own, steps: [...own.steps, step] })
    expect(useUi.getState().dialog).toMatchObject({ type: 'loadQuery' })
    const id = queriesOf(book())[1].id
    await expect(loadTo(id, { sheetId: book().sheets[0].id, row: 0, col: 1 })).rejects.toThrow(/not empty/)
    await loadTo(id, {})
    expect(values(book().sheets[1])[1]).toEqual(['a.csv', 'Rome', 3, 3])
    const db = newDraft(book(), 'people', { kind: 'sqlite', path: 'C:\\d\\x.db', table: 'people' })
    expect((await currentSession().run(withDraft(book(), db), db.id)).rows).toEqual([[1, 'people of C:\\d\\x.db']])
    closeView()
  })

  it('offers to keep a query that cannot be calculated', async () => {
    await show(new Workbook(), null)
    await useDocAllow([fileSource(CSV)])
    const d = newDraft(book(), 'bad', csvSource, [{ op: 'remove', columns: ['Nope'] }]), done = finishDraft(d, {})
    await wait(20)
    expect(message()).toContain('The column “Nope” was not found.')
    answer('Keep Query')
    await done
    await settle()
    expect([queriesOf(book()).map((q) => [q.name, q.load]), book().sheets.length]).toEqual([[['bad', {}]], 1])
  })
})

/** What the user did elsewhere to allow these. */
async function useDocAllow(sources: string[]): Promise<void> { const { allow } = await import('./access'); await allow(book(), sources) }

describe('steps in the editor', () => {
  const columns = [{ name: 'City', type: 'text' as const }, { name: 'Units', type: 'integer' as const }]
  it('joins steps of a kind and names what is missing', () => {
    expect(joined({ op: 'types', types: [['A', 'text'], ['B', 'date']] }, { op: 'types', types: [['B', 'text']] })).toEqual({ op: 'types', types: [['A', 'text'], ['B', 'text']] })
    expect(joined({ op: 'rename', names: [['A', 'X']] }, { op: 'rename', names: [['X', 'Y'], ['B', 'C']] })).toEqual({ op: 'rename', names: [['A', 'Y'], ['B', 'C']] })
    expect(joined({ op: 'rename', names: [['A', 'X']], label: 'Mine' }, { op: 'rename', names: [['X', 'Y']] })).toBeNull()
    expect(moved(['a', 'b', 'c', 'd'], ['b'], 'left')).toEqual(['b', 'a', 'c', 'd'])
    expect(moved(['a', 'b', 'c', 'd'], ['b'], 'right')).toEqual(['a', 'c', 'b', 'd'])
    expect(moved(['a', 'b', 'c', 'd'], ['b', 'd'], 'start')).toEqual(['b', 'd', 'a', 'c'])
    expect(moved(['a', 'b', 'c', 'd'], ['c', 'd'], 'right')).toEqual(['a', 'b', 'c', 'd'])
    expect(stepProblem({ op: 'index', name: 'Units', from: 0, step: 1 }, columns)).toMatch(/already/)
    expect(stepProblem({ op: 'rows', how: 'skip', count: NaN }, columns)).toMatch(/whole number/)
    expect(stepProblem({ op: 'rename', names: [['City', 'Units']] }, columns)).toMatch(/two columns/)
    expect(stepProblem({ op: 'split', column: 'City', by: 'positions', positions: [3, 2] }, columns)).toMatch(/rising/)
    expect(stepProblem({ op: 'extract', columns: ['City'], how: 'between', before: '(' }, columns)).toMatch(/delimiter/)
    expect(stepProblem({ op: 'merge', columns: ['City', 'Units'], separator: ' ', name: 'City' }, columns)).toBeNull()
  })
})
