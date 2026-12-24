/** Versions of workbooks with everything files bring along: saving alone changes nothing, and what a cell keeps elsewhere comes back with it. */
import { readFileSync } from 'node:fs'
import { describe, expect, it } from 'vitest'
import * as cmd from '../commands'
import { addChart, addImage, addShape, updateChart } from '../commands/objects'
import { createEngine } from '../engine'
import { dataTypesFile } from '../io/dataTypes.fixture'
import { importXlsxFast } from '../io/fastImport'
import { everythingFile } from '../io/preserve/fixture'
import { THEME1_XML } from '../io/save/theme1'
import { newControl as controlShape } from '../shapes/controls'
import { newShape, newWordArt, WORDART, type NewShape } from '../shapes/make'
import { exportXlsx, importXlsx } from '../io/xlsx'
import { parseRange } from '../model/address'
import { pictureOf } from '../model/types'
import { Workbook } from '../model/workbook'
import { compareBooks, restoreCells, restoreSheet } from '.'

const PNG = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAYAAAB/qH1jAAAAEUlEQVR42mNk+M9QzwAEYAIAFgcCAfUIcQwAAAAASUVORK5CYII='
const R = (a: string) => parseRange(a)!, at = (a: string) => R(a).start
const NONE = { cells: 0, formats: 0, sheets: [], names: [], more: 0, other: [] }
const open = async (bytes: Uint8Array, read = importXlsxFast as (b: Uint8Array) => Promise<Workbook>) => { const wb = await read(bytes); wb.engine ??= createEngine(wb); return wb }
const file = (path: string) => new Uint8Array(readFileSync(new URL(path, import.meta.url)))
const said = (d: ReturnType<typeof compareBooks>) => [...d.other, ...d.sheets.flatMap((s) => s.other)]

/** Things that lie in, above and around the cells, as both kinds of windows and files know them. */
function full(): Workbook {
  const wb = new Workbook(), s = wb.sheets[0], id = s.id
  createEngine(wb)
  cmd.setRangeInputs(wb, id, at('A1'), [['City', 'Units'], ['Basel', '3'], ['Rome', '4']])
  cmd.placeInCell(wb, id, at('D2'), { src: PNG, alt: 'Logo' })
  addImage(wb, id, { src: PNG, name: 'Photo', anchor: { from: at('F2'), to: at('H6') }, glow: { color: '#FF0000', size: 6 } })
  addImage(wb, id, { src: PNG, anchor: { from: at('F2'), to: at('H6'), ext: { w: 90, h: 60 } }, softEdge: 3 })
  const draw = (shape: NewShape | null, row: number, text?: string) => addShape(wb, id, { ...shape!, ...(text ? { text: { ...shape!.text!, paras: [{ runs: [{ text }] }] } } : {}) }, { from: { row, col: 5 }, to: { row: row + 3, col: 7 } })
  draw(newShape('rect'), 8, 'Typed'); draw(newShape('textBox'), 12); draw(newShape('elbowArrow'), 16)
  const art = newWordArt(WORDART[3][1])
  draw({ ...art, name: 'Bent', text: { ...art.text!, warp: { preset: 'textArchUp' } } }, 20)
  for (const [i, c] of (['checkBox', 'button', 'scrollBar'] as const).entries()) { const { w: _w, h: _h, ...shape } = controlShape(c); draw(shape, 24 + 4 * i) }
  const chart = addChart(wb, id, { type: 'column', title: 'Units', series: [{ name: 'Sheet1!$B$1', categories: 'Sheet1!$A$2:$A$3', values: 'Sheet1!$B$2:$B$3', fill: { gradient: { angle: 90, stops: [{ at: 0, color: '#FF0000' }, { at: 1, color: '#0000FF' }] } } }], anchor: { from: at('J2'), to: at('P16') } } as never)
  updateChart(wb, id, chart as unknown as string, { legend: 'top' })
  cmd.setNote(wb, id, at('A2'), 'plain', 'Me'); cmd.setNote(wb, id, at('B2'), 'colored', 'Me'); cmd.setNoteLook(wb, id, at('B2'), { fill: '#FFEEAA', font: { size: 14, bold: true } })
  cmd.setHidden(wb, id, 'row', 60, 1048575, true)
  cmd.setSheetView(wb, id, { hideOutline: true, ...cmd.viewModePatch(s.props, 'pageLayout') })
  cmd.setBookWindows(wb, [{ sheet: id, sheets: { [id]: { top: at('A20'), active: at('B21') } } }, { sheet: id, sheets: { [id]: { view: { zoom: 2, view: 'pageBreakPreview' } } } }])
  return wb
}

describe('versions of workbooks with all kinds of contents', { timeout: 60_000 }, () => {
  const kinds: [string, () => Promise<Workbook> | Workbook][] = [
    ['made here', full],
    ['stocks and pictures in cells', async () => open(await dataTypesFile(await exportXlsx(new Workbook())))],
    ['slicers and PivotTables of Excel', () => open(file('../io/slicers/fixtures/slicers.xlsx'))],
    ['windows and custom views of Excel', () => open(file('../io/fixtures/windows.xlsx'))],
    ['about everything', async () => open(await everythingFile(THEME1_XML))]
  ]
  for (const [name, make] of kinds) it(`saving alone is no change: ${name}`, async () => {
    const wb = await make(), one = await exportXlsx(wb), then = await open(one, importXlsx), now = await open(await exportXlsx(then))
    expect(compareBooks(wb, then)).toEqual(NONE)
    expect(compareBooks(then, now)).toEqual(NONE)
  })

  it('how windows show it, and what slicers have seen, is no change; what is hidden to the end is one', () => {
    const a = full(), b = full(), id = b.sheets[0].id
    cmd.setBookWindows(b, [{ sheet: id, sheets: { [id]: { top: at('C9') } } }])
    cmd.setSheetView(b, id, cmd.viewModePatch(b.sheets[0].props, undefined))
    a.setWorkbookProps({ ...a.props, slicers: [{ id: 'x', name: 'S', kind: 'slicer', seen: ['a'] }] })
    b.setWorkbookProps({ ...b.props, slicers: [{ id: 'y', name: 'S', kind: 'slicer', seen: ['a', 'b'] }] })
    expect(compareBooks(a, b)).toEqual(NONE)
    cmd.setSheetView(b, id, { hideOutline: false })
    cmd.setHidden(b, id, 'row', 30, 1048575, true)
    expect(said(compareBooks(a, b))).toEqual(['Rows hidden: from 31 on', 'View settings changed'])
    cmd.setHidden(b, id, 'row', 0, 1048575, false)
    expect(said(compareBooks(a, b))).toEqual(['Rows shown again: from 61 on', 'View settings changed'])
  })

  it('objects and hidden rows that moved along with inserted rows are no change, a moved or cut one is', () => {
    const a = full(), b = full(), id = b.sheets[0].id
    cmd.insertRows(b, id, 1, 2)
    const d = compareBooks(a, b)
    expect([d.cells, d.sheets[0].inserted.rows, said(d)]).toEqual([0, 2, []])
    const c = full()
    cmd.moveRange(c, c.sheets[0].id, R('F1:H7'), c.sheets[0].id, at('F30'))
    expect(said(compareBooks(a, c))).toEqual(['Picture “Photo” changed', 'Picture changed'])
  })

  it('table styles and Normal, in a line each', async () => {
    const a = await open(await everythingFile(THEME1_XML)), b = await open(await everythingFile(THEME1_XML)), own = { name: 'Own', table: true, pivot: false, elements: {} }
    b.setWorkbookProps({ ...b.props, tableStyles: [...b.props.tableStyles ?? [], own], defaultStyles: { table: 'Own' } })
    expect(said(compareBooks(a, b))).toEqual(['Default table style changed', 'Table style “Own” added'])
    const c = full()
    cmd.modifyCellStyle(c, 'Normal', { style: { fill: { color: '#FFFFEE' } } } as never)
    expect(said(compareBooks(full(), c))).toContain('Normal style changed')
  })

  it('cells taken back bring their pictures; stocks keep their fields, or become text where the file has none', async () => {
    const then = await open(await dataTypesFile(await exportXlsx(new Workbook()))), now = await open(await exportXlsx(then)), empty = new Workbook()
    createEngine(empty)
    const id = now.sheets[0].id, pick = [{ sheet: 'Sheet1', cells: ['A1', 'B1', 'C1', 'D1'].map(at) }], show = (wb: Workbook) => { const s = wb.sheets[0], v = s.getValue(0, 0), p = pictureOf(s.getValue(0, 3)); return [v && typeof v === 'object' ? v.data?.text : v, s.getValue(0, 1), !!p && wb.online.pictures.has(p.src)] }
    cmd.clearRange(now, id, R('A1:D1'), 'all')
    now.online.pictures.clear()
    restoreCells(now, then, pick)
    expect(show(now)).toEqual(['Contoso Ltd (XTST:CTSO)', 42.5, true])
    expect(compareBooks(then, now).cells).toBe(0)
    const again = await open(await exportXlsx(now))
    expect(show(again)).toEqual(['Contoso Ltd (XTST:CTSO)', 42.5, true])
    restoreSheet(empty, then, 'Sheet1')
    expect([show(empty)[0], show(empty)[2], empty.sheets[0].getValue(1, 0)]).toEqual(['Contoso Ltd (XTST:CTSO)', true, 'Fabrikam Inc (XTST:FBKM)'])
    expect(empty.sheets[0].getValue(0, 0)).toBe('Contoso Ltd (XTST:CTSO)')
    await open(await exportXlsx(empty))
  })

  it('a sheet taken back brings the table styles it needs', () => {
    const a = full(), b = full(), style = { name: 'House', table: true, pivot: false, elements: { 0: { fill: '#112233' } } }
    a.setWorkbookProps({ ...a.props, tableStyles: [style, { ...style, name: 'Unused' }] })
    cmd.createTable(a, a.sheets[0].id, R('A1:B3'), { styleName: 'House' })
    restoreSheet(b, a, 'Sheet1')
    expect([b.props.tableStyles?.map((s) => s.name), b.sheets[0].props.tables[0].styleName]).toEqual([['House'], 'House'])
    b.undo()
    expect(b.props.tableStyles).toBeUndefined()
  })
})
