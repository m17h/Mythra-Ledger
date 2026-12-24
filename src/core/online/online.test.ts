import { describe, expect, it } from 'vitest'
import * as cmd from '../commands'
import { fillDown } from '../commands/fill'
import { defineName } from '../commands/names'
import { getEngine, createEngine } from '../engine'
import { pictureOf } from '../model/types'
import { Workbook } from '../model/workbook'
import { onlineKey, type OnlineKey } from '.'

const PNG = 'data:image/png;base64,iVBORw0KGgo='
const text = (u: string) => onlineKey('text', u), image = (u: string) => onlineKey('image', u)

function book(cells: Record<string, string | number> = {}) {
  const wb = new Workbook()
  createEngine(wb)
  const id = wb.sheets[0].id, wanted: OnlineKey[] = []
  const at = (a: string) => ({ row: Number(a.slice(1)) - 1, col: a.charCodeAt(0) - 65 })
  const set = (a: string, v: string | number) => cmd.setCellInput(wb, id, at(a).row, at(a).col, String(v))
  const get = (a: string) => wb.sheets[0].getCell(at(a).row, at(a).col)?.value ?? null
  const code = (a: string) => (get(a) as { code: string }).code
  const load = (a: string, formula: string, value: never) => wb.transact('load', () => wb.setCell(id, at(a).row, at(a).col, { formula, value }))
  for (const [a, v] of Object.entries(cells)) set(a, v)
  return { wb, id, set, get, code, load, wanted, listen: () => wb.online.listen((k) => wanted.push(...k)), engine: getEngine(wb)! }
}
const settle = () => new Promise<void>((r) => setTimeout(r, 0))

describe('WEBSERVICE', () => {
  it('waits for the answer, takes it, and is not an undo step', async () => {
    const b = book({ A1: 'https://x.test/a' })
    b.listen()
    b.set('B1', '=WEBSERVICE(A1)')
    b.set('C1', '=LEN(B1)&IFERROR(B1," none")')
    b.set('D1', '=FILTERXML(WEBSERVICE(A1),"//i")')
    expect([b.code('B1'), b.code('C1'), b.code('D1')]).toEqual(['#BUSY!', '#BUSY!', '#BUSY!'])
    await settle()
    expect(b.wanted).toEqual([text('https://x.test/a')])
    const label = b.wb.undoLabel, token = b.wb.historyToken
    cmd.onlineAnswers(b.wb, [[b.wanted[0], { text: '<r><i>4</i><i>5</i></r>' }]])
    expect(b.get('B1')).toBe('<r><i>4</i><i>5</i></r>')
    expect(b.get('C1')).toBe('23<r><i>4</i><i>5</i></r>')
    expect([b.get('D1'), b.get('D2')]).toEqual([4, 5])
    expect([b.wb.undoLabel, b.wb.historyToken]).toEqual([label, token])
    // Known answers are not asked for twice; undo and redo need no new one.
    b.wb.undo(); b.wb.undo(); b.wb.undo()
    b.wb.redo()
    expect(b.get('B1')).toBe('<r><i>4</i><i>5</i></r>')
    await settle()
    expect(b.wanted).toHaveLength(1)
  })

  it('refuses what Excel refuses, without asking', async () => {
    const b = book()
    b.listen()
    b.set('A1', '=WEBSERVICE("ftp://x.test/a")')
    b.set('A2', '=WEBSERVICE("file:///c:/x.txt")')
    b.set('A3', '=WEBSERVICE("https://me:secret@x.test/")')
    b.set('A4', '=WEBSERVICE("https://x.test/"&REPT("a",2048))')
    b.set('A5', '=WEBSERVICE("")')
    for (const a of ['A1', 'A2', 'A3', 'A4', 'A5']) expect(b.code(a)).toBe('#VALUE!')
    b.set('B1', '=WEBSERVICE("https://x.test/")')
    await settle()
    expect(b.wanted).toEqual([text('https://x.test/')])
    cmd.onlineAnswers(b.wb, [[b.wanted[0], { text: 'x'.repeat(32768) }]])
    expect(b.code('B1')).toBe('#VALUE!')
    cmd.onlineAnswers(b.wb, [[b.wanted[0], { error: '#CONNECT!' }]])
    expect(b.code('B1')).toBe('#VALUE!')
  })

  it('keeps a value of the file until the user allows the address, and says so for a new one', async () => {
    const b = book({ A1: 'https://x.test/a' })
    b.load('B1', 'WEBSERVICE(A1)', 'saved' as never)
    b.load('B2', 'UPPER(WEBSERVICE(A1))', 'SAVED' as never)
    expect(cmd.onlineKeys(b.wb)).toEqual([text('https://x.test/a')])
    b.listen()
    await settle()
    cmd.onlineAnswers(b.wb, [[text('https://x.test/a'), { blocked: true }]])
    b.engine.recalculate(true)
    expect([b.get('B1'), b.get('B2')]).toEqual(['saved', 'SAVED'])
    // Another address: the old value would be a lie.
    b.set('A1', 'https://y.test/')
    expect(b.code('B1')).toBe('#BUSY!')
    cmd.onlineAnswers(b.wb, [[text('https://y.test/'), { blocked: true }]])
    expect([b.code('B1'), b.code('B2')]).toEqual(['#BLOCKED!', '#BLOCKED!'])
    // Allowed now: asked again.
    b.wanted.length = 0
    cmd.askAgain(b.wb, [text('https://y.test/')])
    expect(b.code('B1')).toBe('#BUSY!')
    await settle()
    expect(b.wanted).toEqual([text('https://y.test/')])
    cmd.onlineAnswers(b.wb, [[text('https://y.test/'), { text: 'new' }]])
    expect([b.get('B1'), b.get('B2')]).toEqual(['new', 'NEW'])
    // Read again: the value stays until the answer is there.
    b.wanted.length = 0
    cmd.askAgain(b.wb, 'all')
    expect(b.get('B1')).toBe('new')
    await settle()
    expect(b.wanted).toEqual([text('https://y.test/')])
  })

  it('does not take a value of another branch for the answer', () => {
    const b = book({ A1: 1 })
    b.listen()
    b.set('B1', '=IF(A1=1,"no",WEBSERVICE("https://x.test/"))')
    expect(b.get('B1')).toBe('no')
    b.set('A1', 2)
    expect(b.code('B1')).toBe('#BUSY!')
  })

  it('is asked for by cells only, not by text that is being typed', async () => {
    const b = book()
    b.listen()
    expect(b.engine.evaluate('WEBSERVICE("https://x.test/")', b.id, { row: 0, col: 0 })).toMatchObject({ code: '#BUSY!' })
    await settle()
    expect(b.wanted).toEqual([])
  })

  it('works through names, fills and spilled ranges', async () => {
    const b = book({ A1: 'https://x.test/1', A2: 'https://x.test/2' })
    b.listen()
    defineName(b.wb, { name: 'Web', formula: '=WEBSERVICE("https://x.test/n")' } as never)
    b.set('C1', '=Web')
    b.set('B1', '=WEBSERVICE(A1:A2)')
    await settle()
    expect(b.wanted.sort()).toEqual(['1', '2', 'n'].map((x) => text(`https://x.test/${x}`)))
    cmd.onlineAnswers(b.wb, b.wanted.map((k) => [k, { text: k.slice(-1) }]))
    expect([b.get('B1'), b.get('B2'), b.get('C1')]).toEqual(['1', '2', 'n'])
  })
})

describe('IMAGE', () => {
  const url = 'https://x.test/a.png'
  const shown = () => {
    const b = book()
    b.listen()
    b.set('A1', `=IMAGE("${url}","Logo")`)
    cmd.onlineAnswers(b.wb, [[image(url), { image: PNG }]])
    return b
  }
  it('gives a picture with alternative text and sizing', () => {
    const b = shown()
    expect(pictureOf(b.get('A1'))).toEqual({ src: url, alt: 'Logo', sizing: 0 })
    expect(b.wb.online.pictures.get(url)).toBe(PNG)
    b.set('A2', `=IMAGE("${url}",12,3,40)`)
    expect(pictureOf(b.get('A2'))).toEqual({ src: url, alt: '12', sizing: 3, height: 40 })
  })
  it('gives the errors of Excel', () => {
    const b = shown()
    const code = (f: string) => { b.set('F9', f); return b.code('F9') }
    expect(code('=IMAGE("")')).toBe('#VALUE!')
    expect(code('=IMAGE("nonsense")')).toBe('#VALUE!')
    expect(code(`=IMAGE("${url}","",4)`)).toBe('#VALUE!')
    expect(code(`=IMAGE("${url}","",3)`)).toBe('#VALUE!')
    expect(code(`=IMAGE("${url}","",0,10,10)`)).toBe('#VALUE!')
    expect(code('=IMAGE("http://x.test/a.png")')).toBe('#BLOCKED!')
    expect(code('=IMAGE("https://x.test/gone.png")')).toBe('#BUSY!')
    cmd.onlineAnswers(b.wb, [[image('https://x.test/gone.png'), { error: '#CONNECT!' }]])
    expect(b.code('F9')).toBe('#CONNECT!')
  })
  it('is a value that is no error but cannot be calculated with, as in Excel', () => {
    const b = shown()
    b.set('B1', '=A1')
    b.set('B2', `=IMAGE("${url}","Other")`)
    const ev = (f: string) => b.engine.evaluate(f, b.id, { row: 20, col: 20 })
    expect(pictureOf(b.get('B1'))?.alt).toBe('Logo')
    expect(ev('=TYPE(A1)')).toBe(128)
    expect(ev('=COUNTIF(A1:A2,A1)')).toBe(1)
    for (const f of ['ISERROR(A1)', 'ISTEXT(A1)', 'ISBLANK(A1)', 'ISNUMBER(A1)', 'ISERR(A1)', 'A1=B2', 'A1=5']) expect(ev(`=${f}`), f).toBe(false)
    expect(ev('=A1=B1')).toBe(true)
    expect(ev('=COUNTA(A1)')).toBe(1)
    expect(ev('=COUNT(A1)')).toBe(0)
    for (const f of ['LEN(A1)', 'A1&"x"', 'A1+1', '-A1', 'SUM(A1)', 'SUM(A1:A3)', 'MAX(A1:A3)', 'UPPER(A1)', 'A1<B1']) expect(ev(`=${f}`), f).toEqual({ type: 'error', code: '#VALUE!' })
    expect(ev('=ERROR.TYPE(A1)')).toMatchObject({ code: '#N/A' })
    for (const f of ['IFERROR(A1,"x")', 'XLOOKUP(1,{0,1},A1:B1)', 'INDEX(A1:B2,1,1)', 'IF(TRUE,A1)']) expect(pictureOf(ev(`=${f}`)), f).toBeTruthy()
  })
  it('stays a picture through copying, filling and undo', () => {
    const b = shown()
    b.set('C1', '=A1'); fillDown(b.wb, b.id, { start: { row: 0, col: 2 }, end: { row: 60, col: 2 } })
    expect(pictureOf(b.get('C1'))).toBeTruthy()
    const clip = cmd.snapshotRange(b.wb, b.id, { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } })
    cmd.pasteRange(b.wb, b.id, { start: { row: 5, col: 5 }, end: { row: 5, col: 5 } }, clip, 'values')
    expect(pictureOf(b.get('F6'))?.alt).toBe('Logo')
    expect(b.wb.sheets[0].getCell(5, 5)!.formula).toBeUndefined()
    b.wb.undo(); b.wb.redo()
    expect(pictureOf(b.get('F6'))?.alt).toBe('Logo')
  })
})
