/** What follows from what: automatic row heights together with columns that fit their numbers and with the Normal style. */
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import * as cmd from '.'
import { createEngine } from '../engine'
import { importXlsxFast } from '../io/fastImport'
import { exportLeanPackage } from '../io/save/prepare'
import { exportXlsx, importXlsx } from '../io/xlsx'
import { regionOf, setUserRegion, US } from '../locale/region'
import { parseRange } from '../model/address'
import { isAutoHeight } from '../model/rowHeight'
import { Workbook } from '../model/workbook'
import { fitNumberColumns } from './fitColumns'

/** Letters half as wide as the font is high; breaks anywhere. */
const fake: cmd.TextMeasure = {
  lines: (wb, st, text, room) => { const px = (st.font?.size ?? wb.props.defaultFont.size) * 4 / 3; return Array.from({ length: room === null ? 1 : Math.max(1, Math.ceil((text.length * px * 0.5) / room)) }, () => px) },
  width: (_wb, _st, text) => text.length * 7
}
beforeEach(() => cmd.setAutoHeights(fake))
afterEach(() => { cmd.setAutoHeights(null); setUserRegion(US) })

const R = (s: string) => parseRange(s)!, LONG = 'some words that need several lines in a narrow column'
/** 1 wrapped, 2 large font, 3 chosen by hand, 4 plain, 5 hidden and wrapped; column A as it is, B by hand, C fitted. */
function setup() {
  const wb = new Workbook()
  createEngine(wb)
  const s = wb.sheets[0], type = (a: string, v: string) => { const { row, col } = R(a).start; cmd.setCellInput(wb, s.id, row, col, v) }
  cmd.formatRange(wb, s.id, R('A1'), { alignment: { wrapText: true } }); type('A1', LONG)
  cmd.formatRange(wb, s.id, R('A2'), { font: { size: 24 } }); type('A2', 'x')
  cmd.formatRange(wb, s.id, R('A3'), { alignment: { wrapText: true } }); type('A3', LONG); cmd.setRowHeights(wb, s.id, 2, 2, 33)
  type('A4', 'plain')
  cmd.formatRange(wb, s.id, R('A5'), { alignment: { wrapText: true } }); type('A5', LONG); cmd.setHidden(wb, s.id, 'row', 4, 4, true)
  cmd.setColWidths(wb, s.id, 1, 1, 150)
  type('C1', '12/24/2026'); fitNumberColumns(wb, s.id, [R('C1')], (t) => t.length * 7 + 5)
  return { wb, s, type }
}
const sizes = (wb: Workbook) => wb.sheets.map((s) => ({ rows: [0, 1, 2, 3, 4, 5, 9].map((r) => [Math.round(s.rowHeight(r) * 100) / 100, isAutoHeight(s.rowHeights.get(r))]), cols: [0, 1, 2, 3].map((c) => [s.colWidth(c), s.bestFit.has(c)]), hidden: [...s.hiddenRows], from: s.props.hiddenFrom, def: [s.props.defaultRowHeight, s.props.defaultColWidth] }))

describe('sizes that follow each other', () => {
  it('a column that grows for a number lets the rows of its wrapped text shrink, in the undo step of the typing', () => {
    const { wb, s, type } = setup(), before = sizes(wb), tall = s.rowHeight(0)
    type('A9', '$1,234,567,890.12')
    fitNumberColumns(wb, s.id, [R('A9')], (t) => t.length * 7 + 5)
    expect([s.colWidth(0), s.bestFit.has(0)]).toEqual([124, true])
    expect(s.rowHeight(0)).toBeLessThan(tall)
    expect(s.rowHeight(2)).toBe(33)
    wb.undo()
    expect([sizes(wb), s.getValue(8, 0)]).toEqual([before, null])
  })
  it.each([
    ['the Normal style', (wb: Workbook) => cmd.modifyCellStyle(wb, 'Normal', { style: { font: { name: 'Calibri', size: 16 } } })],
    ['the fonts of the theme', (wb: Workbook) => { wb.setWorkbookProps({ ...wb.props, defaultFont: { name: 'Calibri', size: 11, scheme: 'minor' } }); cmd.setThemeFonts(wb, 'Wide', 'Segoe UI', 'Segoe UI') }]
  ])('a change of %s fits automatic rows anew and leaves heights chosen by hand, in one undo step', (_n, change) => {
    const { wb, s } = setup(), before = sizes(wb), n = wb.sheets.length
    change(wb)
    const after = sizes(wb)[0]
    expect(s.props.defaultRowHeight).toBeGreaterThan(20)
    // What a freshly made cell with this text would get.
    const { row } = R('A20').start
    cmd.formatRange(wb, s.id, R('A20'), { alignment: { wrapText: true } }); cmd.setCellInput(wb, s.id, row, 0, LONG)
    expect(s.rowHeight(0)).toBe(s.rowHeight(row))
    expect(isAutoHeight(s.rowHeights.get(0))).toBe(true)
    expect([s.rowHeight(2), s.rowHeights.get(2)]).toEqual([33, 33])
    expect(s.rowHeight(3)).toBe(s.props.defaultRowHeight)
    expect(s.rowHeight(1)).toBeGreaterThanOrEqual(41)
    // Columns count digits, whoever set their width, and stay what they were.
    expect(after.cols.map((c) => c[1])).toEqual(before[0].cols.map((c) => c[1]))
    expect(after.cols[1][0]).toBeGreaterThan(150)
    wb.undo(); wb.undo(); wb.undo()
    expect([wb.sheets.length, sizes(wb)]).toEqual([n, before])
    wb.redo()
    expect(sizes(wb)[0]).toEqual(after)
  })
  it('a protected sheet follows the Normal style too, but not in its heights chosen by hand', () => {
    const { wb, s } = setup()
    cmd.protectSheet(wb, s.id, [])
    cmd.modifyCellStyle(wb, 'Normal', { style: { font: { name: 'Calibri', size: 16 } } })
    expect([s.rowHeight(2), s.props.defaultRowHeight > 20]).toEqual([33, true])
  })
})

describe('opening and saving', () => {
  const lean = async (wb: Workbook): Promise<Uint8Array> => { const zip = new JSZip(); for (const p of await exportLeanPackage(wb)) zip.file(p.name, Array.isArray(p.data) ? await new Blob(p.data as never).arrayBuffer() : p.data as never); return zip.generateAsync({ type: 'uint8array' }) }
  const xml = async (b: Uint8Array) => { const x = await (await JSZip.loadAsync(b)).file('xl/worksheets/sheet1.xml')!.async('string'); return [/<sheetFormatPr[^>]*>/.exec(x)![0].replace(/\s(?!default|zero)[\w:]+="[^"]*"/g, ''), ...[...x.matchAll(/<(?:col|row) [^>]*>/g)].map((m) => m[0])] }
  it.each([['US', US], ['Germany', regionOf('de-DE')], ['Switzerland', regionOf('de-CH')]] as const)('an unchanged workbook changes no size, with either reader and either writer (%s)', async (_n, region) => {
    const { wb, s } = setup()
    // Not what this app would choose for the text: another program did.
    wb.withoutHistory(() => { cmd.modifyCellStyle(wb, 'Normal', { style: { font: { name: 'Arial', size: 10 } } }); s.rowHeights.set(3, 47 + 1 / 65536) })
    cmd.setHidden(wb, s.id, 'row', 30, 1048575, true)
    setUserRegion(region)
    for (const write of [exportXlsx, lean]) {
      const first = await write(wb), want = await xml(first)
      expect(want[0]).toContain('zeroHeight="1"')
      for (const read of [importXlsx, importXlsxFast]) {
        const again = await read(first)
        createEngine(again).recalculate(true)
        expect(sizes(again)).toEqual(sizes(wb))
        // Looking at it, and changing something else.
        cmd.setSheetView(again, again.sheets[0].id, { zoom: 1.5, split: { x: 200, y: 100 } })
        cmd.setBookWindows(again, [{ sheet: again.sheets[0].id, sheets: { [again.sheets[0].id]: { top: { row: 3, col: 1 } } } }])
        cmd.setCellInput(again, again.sheets[0].id, 9, 5, 'elsewhere')
        expect(sizes(again)).toEqual(sizes(wb))
        for (const out of [exportXlsx, lean]) expect(sizes(await importXlsx(await out(again)))).toEqual(sizes(wb))
      }
    }
  })
})
