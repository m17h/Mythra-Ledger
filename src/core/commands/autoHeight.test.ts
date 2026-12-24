/** Rows that follow their contents, and heights in files. */
import { readFileSync } from 'node:fs'
import JSZip from 'jszip'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import * as core from '.'
import { createEngine } from '../engine'
import { importXlsxFast } from '../io/fastImport'
import { exportLeanPackage } from '../io/save/prepare'
import { exportLimits } from '../io/sheetWriter'
import { exportXlsx, importXlsx } from '../io/xlsx'
import { inInvariant, regionOf, setUserRegion, US } from '../locale/region'
import { parseRange } from '../model/address'
import { autoHeight, heightFromFile, heightInPoints, isAutoHeight, plainHeight } from '../model/rowHeight'
import { Workbook } from '../model/workbook'
import type { CellStyle } from '../model/types'

/** Letters half as wide as the font is high; breaks anywhere. */
let measured = 0
const fake: core.TextMeasure = {
  lines: (wb, st, text, room) => { measured++; const px = (st.font?.size ?? wb.props.defaultFont.size) * 4 / 3; return text.split('\n').flatMap((p) => Array.from({ length: room === null ? 1 : Math.max(1, Math.ceil((p.length * px * 0.5) / room)) }, () => px)) },
  width: (_wb, _st, text) => text.length * 7
}
beforeEach(() => { measured = 0; core.setAutoHeights(fake) })
afterEach(() => core.setAutoHeights(null))

function setup() {
  const wb = new Workbook()
  createEngine(wb)
  const s = wb.sheets[0]
  const type = (at: string, text: string) => { const r = parseRange(at)!.start; core.setCellInput(wb, s.id, r.row, r.col, text) }
  const format = (range: string, style: CellStyle) => core.formatRange(wb, s.id, parseRange(range)!, style)
  return { wb, s, type, format, height: (row: number) => s.rowHeight(row - 1) }
}
const WRAP: CellStyle = { alignment: { wrapText: true } }
const LONG = 'some words that need several lines in a narrow column'

describe('the mark of an automatic height', () => {
  it('never changes a height that was chosen, and rounds an automatic one to nothing that shows', () => {
    for (let pt = 0; pt <= 409.5; pt += 0.05) {
      const p = Math.round(pt * 100) / 100
      expect(isAutoHeight(heightFromFile(p, true))).toBe(false)
      expect(heightFromFile(p, true)).toBe(p * 4 / 3)
      const a = heightFromFile(p, false)
      expect(isAutoHeight(a)).toBe(true)
      expect(heightInPoints(a)).toBe(p)
      expect(autoHeight(plainHeight(a))).toBe(a)
    }
    expect(isAutoHeight(undefined)).toBe(true)
    expect(isAutoHeight(20)).toBe(false)
  })
})

describe('rows that follow their contents', () => {
  it('grow for a larger font and shrink again, in the same undo step', () => {
    const { wb, height, format, s, type } = setup()
    type('A1', 'x')
    expect(height(1)).toBe(20)
    format('A1', { font: { size: 24 } })
    expect(height(1)).toBe(41)
    wb.undo()
    expect([height(1), s.rowHeights.size]).toEqual([20, 0])
    wb.redo()
    expect(height(1)).toBe(41)
    format('A1', { font: { size: 11 } })
    expect(s.rowHeights.has(0)).toBe(false)
    // A smaller font does not make a row lower than the others.
    format('A1', { font: { size: 6 } })
    expect(height(1)).toBe(20)
    // The font of whole rows counts too.
    core.formatRange(wb, s.id, { start: { row: 4, col: 0 }, end: { row: 4, col: 16383 } }, { font: { size: 24 } })
    expect(height(5)).toBe(41)
  })
  it('grow with wrapped text when it is typed, wrapped, or its column gets narrower', () => {
    const { wb, height, format, type, s } = setup()
    type('A1', LONG)
    expect(height(1)).toBe(20)
    format('A1:A2', WRAP)
    const lines = height(1) / 20
    expect(lines).toBeGreaterThan(3)
    type('A2', LONG)
    expect(height(2)).toBe(height(1))
    core.setColWidths(wb, s.id, 0, 0, 150)
    expect(height(1)).toBeLessThan(lines * 20)
    expect(height(1)).toBeGreaterThan(20)
    core.setColWidths(wb, s.id, 0, 0, 800)
    expect([height(1), height(2)]).toEqual([20, 20])
    wb.undo()
    expect(height(1)).toBeGreaterThan(20)
    core.clearRange(wb, s.id, parseRange('A1:A2')!, 'all')
    expect([height(1), height(2)]).toEqual([20, 20])
    // Line breaks need no narrow column.
    format('C5', WRAP); type('C5', 'a\nb\nc')
    expect(height(5)).toBe(60)
    // Numbers do not wrap.
    format('D6', WRAP); type('D6', '123456789012345')
    expect(height(6)).toBe(20)
  })
  it('see the result of a formula that was just typed', () => {
    const { height, format, type } = setup()
    type('A1', LONG); format('B2', WRAP)
    type('B2', '=A1&A1')
    expect(height(2)).toBeGreaterThan(100)
  })
  it('follow the result of a formula in wrapped text when it changes, as part of the step that changed it', () => {
    const { wb, s, height, format, type } = setup()
    format('B2:B3', WRAP); type('A1', '1'); type('B2', '=REPT("word ",A1)'); type('B3', '=A1')
    expect(height(2)).toBe(20)
    const steps = wb.undoLabel
    type('A1', '30')
    expect(height(2)).toBeGreaterThan(100)
    expect([height(3), isAutoHeight(s.rowHeights.get(1)), wb.undoLabel]).toEqual([20, true, steps])
    wb.undo()
    expect([height(2), s.getValue(0, 0)]).toEqual([20, 1])
    wb.redo()
    expect(height(2)).toBeGreaterThan(100)
    type('A1', '1')
    expect([height(2), s.rowHeights.has(1)]).toEqual([20, false])
    // Chosen by hand it stays; a step that changes nothing there makes none.
    core.setRowHeights(wb, s.id, 1, 1, 33)
    type('A1', '30')
    expect(height(2)).toBe(33)
    wb.tryOut(() => type('A1', '3'))
    expect(s.rowHeight(1)).toBe(33)
  })
  it('all rise for a larger font of whole columns, and come back with it', () => {
    const { wb, s, height, format, type } = setup(), col = (c: number, size: number) => core.formatRange(wb, s.id, { start: { row: 0, col: c }, end: { row: 1048575, col: c } }, { font: { size } })
    format('A1', { font: { size: 20 } }); type('A1', 'x'); format('E2', WRAP); type('E2', 'a\nb\nc'); core.setRowHeights(wb, s.id, 4, 4, 16)
    expect([height(1), height(2)]).toEqual([35, 60])
    col(2, 24)
    expect([height(1), height(2), height(5), height(900), s.props.defaultRowHeight]).toEqual([41, 60, 16, 41, 41])
    wb.undo()
    expect([height(1), height(2), height(900)]).toEqual([35, 60, 20])
    wb.redo()
    col(3, 40)
    expect(height(900)).toBe(68)
    col(3, 11)
    expect(height(900)).toBe(41)
    col(2, 11)
    expect([height(1), height(2), height(5), height(900)]).toEqual([35, 60, 16, 20])
    // A default height that somebody chose is not taken away.
    wb.setSheetProp(s.id, 'defaultRowHeight', 30)
    col(2, 12); col(2, 11)
    expect(height(900)).toBe(30)
  })
  it('allow for small letters what they need, and no less than the default', () => {
    const { height, format, type } = setup()
    format('A1:A2', { ...WRAP, font: { size: 8 } }); type('A1', 'a\nb\nc\nd'); type('A2', 'a')
    expect([height(1), height(2)]).toEqual([60, 20])
  })
  it('are as high as what the user sees in their region, whoever fills them', () => {
    const { wb, s, height, format } = setup(), long = { ...US, longDate: 'dddd, d. mmmm yyyy', tag: 'xx' }
    format('A1:A3', { alignment: { textRotation: 90 }, numberFormat: '[$-F800]dddd, mmmm dd, yyyy' })
    const fill = (row: number) => core.setCellInput(wb, s.id, row, 0, '45000')
    fill(0)
    setUserRegion({ ...long, days: long.days.map((d) => `${d} and much longer`) })
    try {
      fill(1)
      inInvariant(() => fill(2))
      expect(height(2)).toBeGreaterThan(height(1) + 50)
      expect(height(3)).toBe(height(2))
      wb.undo()
      expect(height(3)).toBe(20)
    } finally { setUserRegion(US) }
  })
  it('leave heights chosen by hand, hidden rows and merged text alone, until AutoFit', () => {
    const { wb, s, height, format, type } = setup()
    core.setRowHeights(wb, s.id, 0, 0, 20)
    format('A1:A3', { ...WRAP, font: { size: 20 } })
    expect([height(1), height(2)]).toEqual([20, 35])
    type('A1', LONG)
    expect(height(1)).toBe(20)
    core.mergeCells(wb, s.id, parseRange('A3:B3')!, 'merge')
    type('A3', LONG)
    expect(height(3)).toBe(35)
    core.setHidden(wb, s.id, 'row', 1, 1, true)
    type('A2', LONG)
    expect(s.rowHeights.get(1)).toBe(autoHeight(35))
    core.autofitRows(wb, s.id, 0, 5)
    expect(height(1)).toBeGreaterThan(100)
    type('A1', 'x')
    expect(height(1)).toBe(35)
  })
  it('do not take over the height of a grown row when rows are inserted, and are copied with the sheet', () => {
    const { wb, s, height, format, type } = setup()
    format('A1', WRAP); type('A1', LONG)
    const h = height(1)
    core.insertRows(wb, s.id, 1, 1)
    expect([height(1), height(2)]).toEqual([h, 20])
    core.insertRows(wb, s.id, 0, 1)
    expect(height(2)).toBe(h)
    const copy = core.duplicateSheet(wb, s.id)
    expect([copy.rowHeight(1), isAutoHeight(copy.rowHeights.get(1))]).toEqual([h, true])
    core.setRowHeights(wb, s.id, 3, 3, 55)
    core.insertRows(wb, s.id, 4, 1)
    expect(height(5)).toBe(55)
  })
  it('stay quick and bounded for a large paste of long texts', () => {
    const { wb, s, format } = setup(), n = 20_000
    format(`A1:B${n}`, WRAP)
    const t0 = performance.now()
    core.setRangeInputs(wb, s.id, { row: 0, col: 0 }, Array.from({ length: n }, (_, i) => [`${LONG} ${i}`, 'x'.repeat(i % 100 === 0 ? 32_000 : 5)]))
    expect(performance.now() - t0).toBeLessThan(5000)
    expect(s.rowHeight(0)).toBe(core.MAX_ROW_HEIGHT)
    expect(s.rowHeight(n - 1)).toBeGreaterThan(60)
    core.setRangeInputs(wb, s.id, { row: 0, col: 5 }, Array.from({ length: n }, () => ['plain']))
  })
  it('do nothing where nothing can measure, on import and on undo', () => {
    core.setAutoHeights(null)
    const { height, format, type } = setup()
    format('A1', { font: { size: 40 } }); type('A1', LONG)
    expect(height(1)).toBe(20)
  })
  it('keep what another program measured when it is about the same', () => {
    const { wb, s, height, format, type } = setup()
    format('A1', { font: { size: 24 } })
    wb.withoutHistory(() => wb.setRowHeight(s.id, 0, heightFromFile(31.5, false)))
    type('A1', 'y')
    expect(height(1)).toBeCloseTo(42, 3)
    format('A1', { font: { size: 30 } })
    expect(height(1)).toBeGreaterThan(48)
  })
})

describe('heights in files', () => {
  async function make(): Promise<Workbook> {
    const { wb, s, format, type } = setup()
    format('A1', { font: { size: 24 } }); type('A1', 'x')
    core.setRowHeights(wb, s.id, 1, 1, 20.8)
    core.setHidden(wb, s.id, 'row', 2, 2, true)
    core.formatRange(wb, s.id, { start: { row: 3, col: 0 }, end: { row: 3, col: 16383 } }, { font: { bold: true } })
    type('A2', 'y'); type('A3', 'z')
    return wb
  }
  const lean = async (wb: Workbook): Promise<Uint8Array> => { const zip = new JSZip(); for (const p of await exportLeanPackage(wb)) zip.file(p.name, Array.isArray(p.data) ? await new Blob(p.data as never).arrayBuffer() : p.data as never); return zip.generateAsync({ type: 'uint8array' }) }
  const big = async (wb: Workbook): Promise<Uint8Array> => { const was = exportLimits.largeSheetCells; exportLimits.largeSheetCells = 1; try { return await exportXlsx(wb) } finally { exportLimits.largeSheetCells = was } }
  it.each([['classic', (wb: Workbook) => exportXlsx(wb)], ['classic, large sheet', big], ['lean', lean]] as const)('%s: only heights chosen by hand say so, and both readers know the difference', async (_n, write) => {
    const bytes = await write(await make()), xml = await (await JSZip.loadAsync(bytes)).file('xl/worksheets/sheet1.xml')!.async('string')
    const rows = [...xml.matchAll(/<row\b[^>]*>/g)].map((m) => m[0]), row = (n: number) => rows.find((t) => t.includes(` r="${n}"`))!
    expect(row(1)).toContain('ht="30.75"')
    expect(rows.filter((t) => t.includes('customHeight="1"'))).toEqual([row(2)])
    expect(row(2)).toMatch(/ht="15\.6/)
    for (const read of [importXlsx, importXlsxFast]) {
      const s = (await read(bytes)).sheets[0]
      expect([s.rowHeight(0), isAutoHeight(s.rowHeights.get(0))]).toEqual([41, true])
      expect([s.rowHeight(1), isAutoHeight(s.rowHeights.get(1))]).toEqual([20.8, false])
      expect([isAutoHeight(s.rowHeights.get(2)), isAutoHeight(s.rowHeights.get(3)), s.hiddenRows.has(2)]).toEqual([true, true, true])
    }
  })
  it.each(['io/fixtures/windows.xlsx', 'io/fixtures/formulas.xlsx', 'io/slicers/fixtures/slicers.xlsx', 'io/foreign/fixtures/book.xlsx'])('opening and saving %s changes no height, in any region and with split panes', async (name) => {
    const bytes = new Uint8Array(readFileSync(new URL(`../${name}`, import.meta.url)))
    const heights = async (file: Uint8Array) => {
      const zip = await JSZip.loadAsync(file), out: Record<string, unknown> = {}
      for (const f of zip.file(/^xl\/worksheets\/sheet\d+\.xml$/)) {
        const xml = await f.async('string'), attr = (t: string, a: string) => new RegExp(` ${a}="([^"]*)"`).exec(t)?.[1]
        const def = attr(/<sheetFormatPr[^>]*>/.exec(xml)?.[0] ?? '', 'defaultRowHeight')
        // An automatic height that is the default one is the same as none.
        out[f.name] = [def, ...[...xml.matchAll(/<row\b[^>]*>/g)].flatMap(([t]) => (attr(t, 'ht') === undefined || (attr(t, 'ht') === def && attr(t, 'customHeight') !== '1') ? [] : [[attr(t, 'r'), Number(attr(t, 'ht')), attr(t, 'customHeight') === '1']]))]
      }
      return out
    }
    // The app adds a hidden sheet of its own.
    const was = await heights(bytes)
    for (const read of [importXlsx, importXlsxFast]) for (const region of [US, regionOf('de-DE')]) {
      setUserRegion(region)
      try {
        const wb = await read(bytes)
        createEngine(wb).recalculate(true)
        expect(await heights(await exportXlsx(wb))).toMatchObject(was)
        // Changed somewhere else, and shown in panes.
        for (const s of wb.sheets) if (!s.props.chartSheet) core.setSheetView(wb, s.id, { split: { x: 200, y: 100, to: { row: 5, col: 2 } } })
        wb.transact('Type', () => core.setCellInput(wb, wb.sheets[0].id, 300, 0, '1'), 'user')
        expect(await heights(await exportXlsx(wb))).toMatchObject(was)
      } finally { setUserRegion(US) }
    }
  })
  it('heights of a file by Excel stay as they are, whoever looks', async () => {
    const zip = await JSZip.loadAsync(await exportXlsx(await make())), path = 'xl/worksheets/sheet1.xml'
    zip.file(path, (await zip.file(path)!.async('string')).replace(/<row\b[^>]*? r="1"[^>]*>|<row r="1"[^>]*>/, '<row r="1" spans="1:1" ht="47.25" x14ac:dyDescent="0.25" xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac">'))
    const bytes = await zip.generateAsync({ type: 'uint8array' })
    for (const read of [importXlsx, importXlsxFast]) {
      const wb = await read(bytes)
      createEngine(wb)
      expect(wb.sheets[0].rowHeight(0)).toBe(63)
      core.setCellInput(wb, wb.sheets[0].id, 10, 0, 'elsewhere')
      const again = await (await JSZip.loadAsync(await exportXlsx(wb))).file(path)!.async('string')
      expect(/<row r="1"[^>]*>/.exec(again)![0]).toMatch(/ht="47\.25"(?!.*customHeight)/)
    }
  })
})
