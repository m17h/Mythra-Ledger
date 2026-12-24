import { afterAll, beforeAll, beforeEach, describe, expect, it, vi } from 'vitest'
import * as cmd from '@core/commands'
import { createEngine, setLoadHint } from '@core/engine'
import { exportXlsx, importXlsx } from '@core/io/xlsx'
import { pictureOf } from '@core/model/types'
import { Workbook } from '@core/model/workbook'
import { localAddress } from '@core/online/pictures'
import { covered, webSource } from '../../../shared/dataSources'

/** The main process, as far as this window can tell. */
const web = new Map<string, { body: string | Uint8Array; type?: string; local?: boolean }>()
const reads: string[] = [], options: Record<string, unknown>[] = []
let granted = new Set<string>(), doc = '', hold: Promise<void> | null = null
const remembered = new Map<string, string[]>()
const api = {
  document: async (id: string, path: string | null) => { doc = id; granted = new Set(path ? remembered.get(path) : []); return [...granted] },
  allow: async (id: string, path: string | null, sources: string[]) => { if (id !== doc) throw new Error('gone'); for (const s of sources) granted.add(s); if (path) remembered.set(path, [...granted]) },
  web: async (_id: string, url: string, o: Record<string, unknown>) => {
    if (!covered(granted, webSource(url)!)) { reads.push(`refused ${url}`); return { failure: 'refused', message: 'no' } }
    const page = web.get(url)
    if (page?.local && !covered(granted, webSource(url)!.replace('web:', 'local:'))) return { failure: 'local', message: 'This address is on your own network.' }
    reads.push(url)
    options.push(o)
    if (hold) await hold
    return page ? { ok: { url, status: 200, type: page.type ?? 'text/plain', bytes: typeof page.body === 'string' ? new TextEncoder().encode(page.body) : page.body.slice() } } : { failure: 'status', message: '404' }
  },
  onSaved: () => () => {}
}

import { run } from '../commands/registry'
import { registerActions } from '../commands/actions'
import { beginEdit, commitEdit } from '../editing/session'
import { hostFor } from '../host/current'
import { cmd as uiCmd, objectsCmd } from '../host/cmd'
import { cellMenu } from '../menus/menus'
import { registerObjectActions } from '../objects/objectActions'
import { useObjects } from '../objects/state'
import { useDoc } from '../state/doc'
import { cellPicture, onMissingPictures, pictureBox } from '../grid/cellPictures'
import { pagesInRange, renderPage } from '../print/printRender'
import { currentJob, objectsOf, renderContext } from '../print/printJob'
import { enableContent, useAccess } from './access'
import { installLinks } from './links'
import { installOnline } from './online'

const PNG = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=='), (c) => c.charCodeAt(0))
const wait = (ms: number) => new Promise((r) => setTimeout(r, ms))
const settle = () => wait(120)
const book = () => useDoc.getState().workbook
const value = (row: number, col = 0) => { const v = book().sheets[0].getValue(row, col); return v && typeof v === 'object' ? pictureOf(v)?.src ?? v.code : v }
const blocked = () => useAccess.getState().blocked
async function show(wb: Workbook, path: string | null): Promise<void> { useDoc.getState().setWorkbook(wb, path); await settle() }
async function type(row: number, text: string): Promise<void> {
  useDoc.getState().setSelection({ active: { row, col: 0 }, ranges: [{ start: { row, col: 0 }, end: { row, col: 0 } }] })
  beginEdit({ text })
  expect(await commitEdit(null)).toBe(true)
  await settle()
}
/** A file from someone else, with the answers its cells had. */
async function received(formulas: string[], answers: Parameters<typeof cmd.onlineAnswers>[1] = []): Promise<Workbook> {
  const wb = new Workbook()
  createEngine(wb)
  wb.online.listen(() => {})
  cmd.setRangeInputs(wb, wb.sheets[0].id, { row: 0, col: 0 }, formulas.map((f) => [f]))
  await wait(5)
  cmd.onlineAnswers(wb, answers)
  // As the app opens what Excel wrote: the values of the file count.
  const back = await importXlsx(await exportXlsx(wb))
  setLoadHint(back, { trustCachedValues: true })
  createEngine(back)
  return back
}
const RATE = 'https://api.example.com/rate', LOGO = 'https://img.example.org/logo.png'

let off: (() => void)[] = []
beforeAll(() => {
  vi.stubGlobal('window', Object.assign(new EventTarget(), { api: { data: api } }))
  registerActions(); registerObjectActions()
  off = [installLinks(), installOnline()]
})
afterAll(() => { for (const f of off) f(); vi.unstubAllGlobals() })
beforeEach(() => { web.clear(); reads.length = 0; options.length = 0; remembered.clear(); hold = null; web.set(RATE, { body: '1.08' }); web.set(LOGO, { body: PNG, type: 'image/png' }) })

describe('answers from the web', () => {
  it('reads what the user types; the cell waits meanwhile', async () => {
    await show(new Workbook(), null)
    let go = () => {}
    hold = new Promise((r) => { go = r })
    await type(0, `=VALUE(WEBSERVICE("${RATE}"))*100`)
    expect(value(0)).toBe('#BUSY!')
    expect(reads).toEqual([RATE])
    go()
    await settle()
    expect(value(0)).toBe(108)
    expect(blocked()).toEqual([])
    // The same address again needs no second reading.
    await type(1, `=WEBSERVICE("${RATE}")`)
    expect(value(1)).toBe('1.08')
    expect(reads).toEqual([RATE])
    // Answers are no steps of their own.
    run('edit.undo')
    await settle()
    expect(value(1)).toBe(null)
    expect(value(0)).toBe(108)
  })

  it('opening a file reads nothing; Enable Content does, and is remembered for the file', async () => {
    const make = () => received([`=WEBSERVICE("${RATE}")`, `=IMAGE("${LOGO}","Logo")`, '=A1&"!"'], [[`text ${RATE}`, { text: '1.01' }], [`image ${LOGO}`, { error: '#CONNECT!' }]])
    await show(await make(), 'C:\\d\\theirs.xlsx')
    expect(reads).toEqual([])
    expect([...blocked()].sort()).toEqual(['web:api.example.com', 'web:img.example.org'])
    expect([value(0), value(2)]).toEqual(['1.01', '1.01!'])
    // Calculating does not read either.
    run('formulas.recalcAll')
    await settle()
    expect(reads).toEqual([])
    expect(value(0)).toBe('1.01')
    await enableContent()
    await settle()
    expect(reads.sort()).toEqual([RATE, LOGO].sort())
    expect(blocked()).toEqual([])
    expect([value(0), value(1), value(2)]).toEqual(['1.08', LOGO, '1.08!'])
    expect(useDoc.getState().dirty).toBe(false)
    // Opened again: allowed. What has a value keeps it, the rest is read.
    reads.length = 0
    await show(await make(), 'C:\\d\\theirs.xlsx')
    expect(blocked()).toEqual([])
    expect(reads).toEqual([LOGO])
    expect(value(0)).toBe('1.01')
    run('formulas.recalcAll')
    await settle()
    expect(value(0)).toBe('1.08')
  })

  it('a formula that nobody typed (a tool, a paste) only asks', async () => {
    await show(new Workbook(), null)
    uiCmd.setRangeInputs(book(), book().sheets[0].id, { row: 0, col: 0 }, [[`=WEBSERVICE("${RATE}")`]])
    await settle()
    expect(value(0)).toBe('#BLOCKED!')
    expect(reads).toEqual([])
    expect(blocked()).toEqual(['web:api.example.com'])
    // Deleted again: nothing to ask for.
    uiCmd.clearRange(book(), book().sheets[0].id, { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } })
    await wait(350)
    expect(blocked()).toEqual([])
  })

  it('addresses on the own network are asked for by themselves', async () => {
    const url = 'http://router.example.com/status'
    web.set(url, { body: 'up', local: true })
    await show(await received([`=WEBSERVICE("${url}")`]), 'C:\\d\\theirs.xlsx')
    expect(blocked()).toEqual(['web:router.example.com'])
    await enableContent()
    await settle()
    expect([value(0), blocked(), reads]).toEqual(['#BLOCKED!', ['local:router.example.com'], []])
    await enableContent()
    await settle()
    expect([value(0), blocked(), reads]).toEqual(['up', [], [url]])
  })

  it('answers that cannot be used are errors, and F9 tries those again', async () => {
    await show(new Workbook(), null)
    web.set('https://a.example/long', { body: 'x'.repeat(32768) })
    web.set('https://a.example/text.png', { body: '<svg onload="alert(1)"/>', type: 'image/png' })
    await type(0, '=WEBSERVICE("https://a.example/none")')
    await type(1, '=WEBSERVICE("https://a.example/long")')
    await type(2, '=IMAGE("https://a.example/text.png")')
    await type(3, `=WEBSERVICE("${RATE}")`)
    expect([value(0), value(1), value(2), value(3)]).toEqual(['#VALUE!', '#VALUE!', '#CONNECT!', '1.08'])
    expect(options[1]).toMatchObject({ maxBytes: 131068 })
    web.set('https://a.example/none', { body: 'here now' })
    reads.length = 0
    run('formulas.recalc')
    await settle()
    expect(value(0)).toBe('here now')
    expect(reads.sort()).toEqual(['https://a.example/long', 'https://a.example/none', 'https://a.example/text.png'])
  })

  it('reads text in the character set of the answer', async () => {
    await show(new Workbook(), null)
    web.set('https://a.example/latin', { body: Uint8Array.from([0x63, 0x61, 0x66, 0xe9]), type: 'text/plain; charset=iso-8859-1' })
    await type(0, '=WEBSERVICE("https://a.example/latin")')
    expect(value(0)).toBe('café')
  })
})

describe('pictures in cells', () => {
  it('places them as the sizing says', () => {
    const pic = (sizing: 0 | 1 | 2 | 3, more = {}) => ({ src: '', sizing, ...more }), own = { w: 200, h: 100 }
    expect(pictureBox(pic(0), own, 100, 80, 1)).toEqual({ x: 0, y: 30, w: 100, h: 50 })
    expect(pictureBox(pic(0), own, 100, 80, 1, 'left', 'top')).toEqual({ x: 0, y: 0, w: 100, h: 50 })
    expect(pictureBox(pic(1), own, 100, 80, 1)).toEqual({ x: 0, y: 0, w: 100, h: 80 })
    expect(pictureBox(pic(2), own, 300, 300, 2, 'right', 'middle')).toEqual({ x: -100, y: 50, w: 400, h: 200 })
    expect(pictureBox(pic(3, { height: 50 }), own, 100, 80, 1)).toEqual({ x: 0, y: 30, w: 100, h: 50 })
    expect(pictureBox(pic(3, { height: 50, width: 40 }), own, 100, 80, 1)).toEqual({ x: 30, y: 30, w: 40, h: 50 })
  })

  it('the window gets the pictures of a file from where its cells live, and prints them', async () => {
    const wb = await received([`=IMAGE("${LOGO}","Our logo")`], [[`image ${LOGO}`, { image: `data:image/png;base64,${btoa(String.fromCharCode(...PNG))}` }]])
    await show(wb, 'C:\\d\\pic.xlsx')
    expect(value(0)).toBe(LOGO)
    if (hostFor(book())) expect(book().online.pictures.size).toBe(0)
    cellPicture(book(), LOGO)
    await settle()
    expect(book().online.pictures.get(LOGO)).toMatch(/^data:image\/png;base64,/)
    expect(reads).toEqual([])
    const job = currentJob({ what: 'active' } as never), page = pagesInRange(job)[0]
    const html = renderPage(page, { ...renderContext(job.total), ...(await objectsOf(page)) } as never)
    expect(html).toMatch(/<img src="data:image\/png;base64,[^"]+" alt="Our logo"/)
  })

  it('Place in Cell and Place over Cells, on a picture that is there', async () => {
    const wb = new Workbook(), src = `data:image/png;base64,${btoa(String.fromCharCode(...PNG))}`, address = localAddress(src)
    createEngine(wb)
    await show(wb, null)
    const s = () => book().sheets[0], id = s().id
    objectsCmd.addImage(book(), id, { id: 'p1', src, alt: 'Dot', anchor: { from: { row: 2, col: 0, dx: 4, dy: 4 }, to: { row: 5, col: 1 } } })
    await settle()
    useObjects.getState().select({ sheetId: id, id: 'p1', kind: 'image' })
    await run('picture.placeInCell')
    await settle()
    expect([value(2), s().props.images.length, book().online.pictures.get(address)]).toEqual([address, 0, src])
    useDoc.getState().setSelection({ active: { row: 2, col: 0 }, ranges: [{ start: { row: 0, col: 0 }, end: { row: 4, col: 1 } }] })
    expect(cellMenu().some((i) => i.command === 'picture.placeOverCells')).toBe(true)
    await run('picture.placeOverCells')
    await settle()
    expect([value(2), s().props.images.map((i) => [i.src, i.alt, i.anchor.from.row])]).toEqual([null, [[src, 'Dot', 2]]])
    expect(cellMenu().some((i) => i.command === 'picture.placeOverCells')).toBe(false)
    await run('edit.undo')
    await settle()
    expect([value(2), s().props.images.length]).toEqual([address, 0])
  })

  it('a picture nobody has is looked for once', async () => {
    const seen: string[][] = []
    const stop = onMissingPictures((_, s) => seen.push(s))
    cellPicture(book(), 'cell:gone'); cellPicture(book(), 'cell:gone')
    await settle()
    stop()
    expect(seen).toEqual([['cell:gone']])
    off.push(installOnline())
  })
})
