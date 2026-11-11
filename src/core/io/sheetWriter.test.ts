import { afterEach, describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { Workbook } from '../model/workbook'
import { createEngine } from '../engine'
import * as cmd from '../commands'
import { exportXlsx, importXlsx } from './xlsx'
import { exportLimits, LARGE_SHEET_CELLS, snapshotCells } from './sheetWriter'
import { findAll, local, parseXml } from './xmlTree'
import { addSparklines } from '../commands/sparklines'

afterEach(() => {
  exportLimits.largeSheetCells = LARGE_SHEET_CELLS
})

function rich(): Workbook {
  const wb = new Workbook()
  createEngine(wb)
  const s = wb.sheets[0]
  const set = (a: string, v: string) => {
    const m = /^([A-Z]+)(\d+)$/.exec(a)!
    const col = m[1].split('').reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1
    cmd.setCellInput(wb, s.id, Number(m[2]) - 1, col, v)
  }
  wb.transact('seed', () => {
    set('A1', 'Name'); set('B1', 'Qty'); set('C1', 'Price'); set('D1', 'Total')
    for (let r = 2; r <= 40; r++) {
      set(`A${r}`, r % 7 === 0 ? '  padded & <odd> "text"  ' : `Item ${r}`)
      set(`B${r}`, String(r))
      set(`C${r}`, String(r * 1.25))
      set(`D${r}`, `=B${r}*C${r}`)
    }
    set('E2', 'TRUE'); set('E3', '=1/0'); set('E4', '=SEQUENCE(3)'); set('F2', '=A2&"!"'); set('F3', '1/2/2024')
    set('G2', '=IF(B2>1,"","x")')
  })
  cmd.formatRange(wb, s.id, { start: { row: 0, col: 0 }, end: { row: 0, col: 3 } }, { font: { bold: true }, fill: { color: '#FFEEAA' } })
  cmd.formatRange(wb, s.id, { start: { row: 1, col: 2 }, end: { row: 39, col: 3 } }, { numberFormat: '$#,##0.00' })
  wb.transact('layout', () => {
    wb.setRowHeight(s.id, 5, 30)
    wb.setRowHidden(s.id, 8, true)
    wb.setRowHeight(s.id, 60, 40) // a row with no cells
    wb.setColWidth(s.id, 0, 140)
    wb.setComment(s.id, 2, 0, { text: 'note', author: 'me' })
    wb.setHyperlink(s.id, 3, 1, { target: 'https://example.com' })
  })
  cmd.mergeCells(wb, s.id, { start: { row: 45, col: 0 }, end: { row: 45, col: 2 } }, 'center')
  addSparklines(wb, s.id, 'line', 'B2:C10', { start: { row: 1, col: 9 }, end: { row: 9, col: 9 } })
  return wb
}

function dump(wb: Workbook) {
  const s = wb.sheets[0]
  const cells = [...s.cells].sort((a, b) => a[0] - b[0]).map(([k, c]) => [k, c.formula ?? null, c.formula !== undefined ? null : c.value, JSON.stringify(wb.styles.get(c.styleId ?? 0)), !!c.spillParent])
  return {
    cells,
    rows: [...s.rowHeights].sort(),
    hidden: [...s.hiddenRows],
    cols: [...s.colWidths],
    comments: [...s.comments].map(([k, c]) => [k, c.text]),
    links: [...s.hyperlinks].map(([k, l]) => [k, l.target]),
    merges: s.props.merges,
    sparks: s.props.sparklines?.[0].sparklines.length
  }
}

describe('streaming sheet writer', () => {
  it('produces the same workbook as the ExcelJS path, with well-formed XML', async () => {
    const wb = rich()
    exportLimits.largeSheetCells = Infinity
    const normal = await importXlsx(await exportXlsx(wb))
    exportLimits.largeSheetCells = 0
    const bytes = await exportXlsx(wb)
    const streamed = await importXlsx(bytes)
    expect(dump(streamed)).toEqual(dump(normal))
    const zip = await JSZip.loadAsync(bytes)
    const root = parseXml(await zip.file('xl/worksheets/sheet1.xml')!.async('string'))
    // CT_Worksheet order: dimension … sheetData … extLst
    const order = root.children.map((c) => local(c.name))
    expect(order.indexOf('dimension')).toBeLessThan(order.indexOf('sheetData'))
    expect(order.at(-1)).toBe('extLst')
    expect(findAll(root, 'dimension')[0].attrs.ref).toBe('A1:G46')
    const rows = findAll(root, 'row').map((r) => Number(r.attrs.r))
    expect(rows).toEqual([...rows].sort((a, b) => a - b))
    expect(rows).toContain(61) // row with only a height
    const e4 = findAll(root, 'c').find((c) => c.attrs.r === 'E4')!
    expect(e4.attrs.cm).toBe('1')
  })

  it('snapshots are consistent: edits made while saving are not in the file', async () => {
    const wb = rich()
    exportLimits.largeSheetCells = 0
    const s = wb.sheets[0]
    const pending = exportXlsx(wb)
    // runs while the export is suspended at its first await
    cmd.setCellInput(wb, s.id, 1, 1, '999')
    const back = await importXlsx(await pending)
    expect(back.sheets[0].getValue(1, 1)).toBe(2)
  })

  it('snapshot sorts row-major regardless of insertion order', () => {
    const wb = new Workbook()
    const s = wb.sheets[0]
    wb.transact('x', () => {
      for (const [r, c] of [[5, 3], [0, 9], [5, 1], [2, 2], [0, 0]]) wb.setCell(s.id, r, c, { value: r * 10 + c })
    })
    const snap = snapshotCells(s)
    expect([...snap.keys].map((k) => s.cells.get(k)!.value)).toEqual([0, 9, 22, 51, 53])
    expect(snap.cells.map((c) => c.value)).toEqual([0, 9, 22, 51, 53])
  })
})
