import { describe, it, expect } from 'vitest'
import ExcelJS from 'exceljs/dist/exceljs.min.js'
import { Workbook } from '../model/workbook'
import { setRangeInputs, formatRange as applyFormat, mergeCells, addSheet, setColWidths, setRowHeights, setHidden, setSheetProps } from '../commands'
import { parseRange, cellKey, formatAddress } from '../model/address'
import type { BorderStyle } from '../model/types'
import { exportXlsx, importXlsx } from './xlsx'
import { charsToPixels, digitPixels, pixelsToChars, standardPixels } from './colWidths'
import { openXml, elements } from './ooxml'

const range = (s: string) => parseRange(s)!
describe('XLSX browser adapter (also runs under Node)', () => {
  it('round-trips values, formulas/caches, complete styles, merges and layout through commands', async () => {
    const wb = new Workbook(), s = wb.sheets[0]
    setRangeInputs(wb, s.id, { row: 0, col: 0 }, [[12.5, 'text', true, { value: { type: 'error', code: '#DIV/0!' } }], [{ formula: 'A1*2' }]])
    s.getCell(1, 0)!.value = 25 // engine-owned cache, no engine required in IO tests
    applyFormat(wb, s.id, range('A1'), { font: { name: 'Aptos', size: 14, bold: true, italic: true, underline: 'double', strike: true, color: '#123456', vertAlign: 'superscript' }, fill: { color: '#FFCC00', pattern: 'darkGrid', patternColor: '#112233' }, border: { top: { style: 'mediumDashDotDot', color: '#FF0000' }, bottom: { style: 'slantDashDot' }, left: { style: 'hair' }, right: { style: 'double' }, diagonal: { style: 'dotted', color: '#0000FF' } }, alignment: { horizontal: 'right', vertical: 'middle', textRotation: 45, wrapText: true, shrinkToFit: true, indent: 2 }, numberFormat: '0.00', protection: { locked: false, hidden: true } })
    mergeCells(wb, s.id, range('B3:D3'))
    setColWidths(wb, s.id, 1, 1, 110); setRowHeights(wb, s.id, 2, 2, 32)
    setHidden(wb, s.id, 'row', 4, 4, true); setHidden(wb, s.id, 'col', 5, 5, true)
    setSheetProps(wb, s.id, { freeze: { rows: 1, cols: 2 }, zoom: 1.25, showGridlines: false, tabColor: '#AABBCC', rowGroups: [{ start: 1, end: 4, level: 1, collapsed: true }] })
    const read = await importXlsx(await exportXlsx(wb)), t = read.sheets[0]
    expect(read.canUndo).toBe(false)
    expect(t.getValue(0, 0)).toBe(12.5); expect(t.getValue(0, 1)).toBe('text'); expect(t.getValue(0, 2)).toBe(true)
    expect(t.getValue(0, 3)).toEqual({ type: 'error', code: '#DIV/0!' })
    expect(t.getCell(1, 0)).toMatchObject({ formula: 'A1*2', value: 25 })
    expect(read.styles.get(t.getCell(0, 0)?.styleId)).toEqual(wb.styles.get(s.getCell(0, 0)?.styleId))
    expect(t.props.merges).toEqual(s.props.merges)
    expect(t.colWidths.get(1)).toBe(110); expect(t.rowHeights.get(2)).toBe(32)
    expect(t.hiddenRows.has(4)).toBe(true); expect(t.hiddenCols.has(5)).toBe(true)
    expect(t.props).toMatchObject({ freeze: { rows: 1, cols: 2 }, zoom: 1.25, showGridlines: false, tabColor: '#AABBCC', rowGroups: s.props.rowGroups })
  })
  it('keeps notes, hyperlinks, names (including constants and sheet scopes), filters, validation, CF, tables, print and protection', async () => {
    const wb = new Workbook(), s = wb.sheets[0]
    setRangeInputs(wb, s.id, { row: 0, col: 0 }, [['Name', 'Amount'], ['One', 1], ['Two', 2]])
    wb.setNames([{ name: 'Tax', formula: '0.07', comment: 'constant' }, { name: 'Local', formula: 'Sheet1!$B$2', scopeSheetId: s.id }])
    wb.setWorkbookProps({ ...wb.props, title: 'Test', author: 'Ada', calcMode: 'manual', iterativeCalc: { enabled: true, maxIterations: 20, maxChange: 0.01 } })
    wb.setComment(s.id, 1, 0, { text: 'A note', author: 'Ada', replies: [{ text: 'reply', author: 'Grace' }] })
    wb.setHyperlink(s.id, 1, 0, { target: 'https://example.com', tooltip: 'Example' })
    setSheetProps(wb, s.id, {
      autoFilter: { range: range('A1:B3'), columns: { 0: { values: ['One'] }, 1: { custom: [{ operator: 'greaterThan', value: '0' }] } }, sort: [{ col: 1, descending: true }] },
      conditionalFormats: [{ id: 'cf', ranges: [range('B2:B3')], priority: 1, stopIfTrue: true, rules: [{ type: 'cellIs', operator: 'greaterThan', values: ['1'], style: { font: { bold: true } } }] }],
      dataValidations: [{ id: 'dv', ranges: [range('D1:D5')], type: 'list', formulas: ['"Yes,No"'], allowBlank: true, showDropdown: false, prompt: 'Choose' }],
      tables: [{ id: 't', name: 'TestTable', range: range('A1:B3'), columns: [{ name: 'Name' }, { name: 'Amount' }], headerRow: true, totalsRow: false, styleName: 'TableStyleMedium2', showBandedRows: true }],
      protection: { enabled: true, allowSort: true, allowSelectLockedCells: false },
      print: { orientation: 'landscape', paperSize: '9', printArea: range('A1:D8'), printTitlesRows: [0, 1], printTitlesCols: [0, 0], header: '&CReport', footer: '&P', fitToWidth: 1, gridlines: true }
    })
    const bytes = await exportXlsx(wb), result = await importXlsx(bytes), t = result.sheets[0]
    expect(result.props).toEqual(wb.props)
    expect(result.names).toEqual(wb.names.map(n => ({ ...n, scopeSheetId: n.scopeSheetId ? t.id : undefined })))
    expect(t.comments.get(cellKey(1, 0))).toEqual(s.comments.get(cellKey(1, 0)))
    expect(t.hyperlinks.get(cellKey(1, 0))).toEqual(s.hyperlinks.get(cellKey(1, 0)))
    for (const key of ['autoFilter', 'conditionalFormats', 'dataValidations', 'tables', 'protection'] as const) expect(t.props[key]).toEqual(s.props[key])
    expect(t.props.print).toMatchObject(s.props.print!)
    const xml = await openXml(bytes)
    expect(xml.workbook).toContain('localSheetId="0"')
    expect(xml.workbook).toContain('calcMode="manual"')
    const sheetXml = await xml.zip.file(xml.sheets[0].path)!.async('string')
    expect(sheetXml).toContain('stopIfTrue="1"')
    expect(sheetXml).toContain('<customFilter operator="greaterThan" val="0"/>')
  })
  it('imports external rich text, JS dates, shared formulas, legacy arrays, native CF and hidden sheets without sidecar', async () => {
    const x = new ExcelJS.Workbook(), s = x.addWorksheet('External')
    s.getCell('A1').value = { richText: [{ text: 'Hello ' }, { text: 'world', font: { bold: true } }] }
    s.getCell('B1').value = new Date('2025-03-14T12:00:00Z'); s.getCell('B1').numFmt = 'yyyy-mm-dd hh:mm'
    const shared = { formula: 'B2*2', result: 4, shareType: 'shared', ref: 'A2:A3' }
    s.getCell('A2').value = shared
    s.getCell('A3').value = { sharedFormula: 'A2', result: 6 }
    const array = { formula: 'TRANSPOSE(A2:A3)', result: 4, shareType: 'array', ref: 'D1:E1' }
    s.getCell('D1').value = array
    s.getCell('E1').value = 6
    s.getCell('F8').font = { bold: true }
    s.getRow(10).height = 27; s.getRow(11).hidden = true; s.getRow(11).height = 15
    s.addConditionalFormatting({ ref: 'A2:A3', rules: [{ type: 'cellIs', operator: 'greaterThan', formulae: [2], style: { font: { bold: true } }, priority: 1 }] })
    x.addWorksheet('Hidden', { state: 'veryHidden' })
    const wb = await importXlsx(new Uint8Array(await x.xlsx.writeBuffer())), t = wb.sheets[0]
    expect(t.getValue(0, 0)).toBe('Hello world')
    expect(t.getValue(0, 1)).toBe(45730.5)
    expect(t.getCell(1, 0)).toMatchObject({ formula: 'B2*2', value: 4 })
    expect(t.getCell(2, 0)).toMatchObject({ formula: 'B3*2', value: 6 })
    expect(t.getCell(0, 3)?.arrayRange).toEqual(range('D1:E1'))
    expect(wb.styles.get(t.getCell(7, 5)?.styleId).font?.bold).toBe(true)
    expect(t.rowHeights.get(9)).toBe(36); expect(t.hiddenRows.has(10)).toBe(true)
    expect(t.props.conditionalFormats[0].rules[0].type).toBe('cellIs')
    expect(wb.sheets[1].props.hidden).toBe(true)
  })
  it('preserves exact early-1900 date serials and the 1904 system', async () => {
    for (const date1904 of [false, true]) {
      const x = new ExcelJS.Workbook(); x.properties.date1904 = date1904
      const s = x.addWorksheet('Dates')
      for (const [i, value] of [1, 59, 60, 61, 45730].entries()) { s.getCell(i + 1, 1).value = value; s.getCell(i + 1, 1).numFmt = 'm/d/yyyy' }
      const read = await importXlsx(new Uint8Array(await x.xlsx.writeBuffer()))
      expect([0, 1, 2, 3, 4].map(i => read.sheets[0].getValue(i, 0))).toEqual([1, 59, 60, 61, 45730].map(n => n + (date1904 ? 1462 : 0)))
    }
  })
  it('preserves images with pixel anchors and hidden sheets and excludes internal metadata from the model', async () => {
    const wb = new Workbook(), s = wb.sheets[0]
    addSheet(wb, 'Hidden'); wb.setSheetProp(wb.sheets[1].id, 'hidden', true)
    wb.setSheetProp(s.id, 'images', [{ id: 'image', src: 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+aN1sAAAAASUVORK5CYII=', anchor: { from: { row: 1, col: 1, dx: 5, dy: 7 }, to: { row: 4, col: 3, dx: 6, dy: 8 } } }])
    const read = await importXlsx(await exportXlsx(wb))
    expect(read.sheets).toHaveLength(2)
    expect(read.sheets[1].props.hidden).toBe(true)
    expect(read.sheets[0].props.images[0].src).toBe(s.props.images[0].src)
    expect(read.sheets[0].props.images[0].anchor).toEqual(s.props.images[0].anchor)
  })
  it('exports dynamic-array metadata separately from legacy CSE arrays', async () => {
    const wb = new Workbook(), s = wb.sheets[0]
    wb.setCell(s.id, 0, 0, { value: 1, formula: 'SEQUENCE(2)' })
    wb.setCell(s.id, 1, 0, { value: 2 }); s.getCell(1, 0)!.spillParent = { row: 0, col: 0 }
    const bytes = await exportXlsx(wb), xml = await openXml(bytes)
    expect(xml.zip.file('xl/metadata.xml')).not.toBeNull()
    const sheet = await xml.zip.file(xml.sheets[0].path)!.async('string')
    expect(elements(sheet, 'c')[0].attrs.cm).toBe('1')
    expect(elements(sheet, 'f')[0].attrs.ref).toBe('A1:A2')
    const read = await importXlsx(bytes)
    expect(read.sheets[0].getCell(0, 0)?.formula).toBe('SEQUENCE(2)')
    expect(read.sheets[0].getCell(0, 0)?.arrayRange).toBeUndefined()
  })
  it('converts character units and pixel dimensions', () => {
    // As measured in Excel: the padding is already in the number.
    for (const [w, px] of [[1.7109375, 12], [9.140625, 64], [10.7109375, 75], [50.7109375, 355]]) { expect(charsToPixels(w)).toBe(px); expect(pixelsToChars(px)).toBe(w) }
    const arial = digitPixels({ name: 'Arial', size: 11 })
    expect([charsToPixels(9, arial), charsToPixels(10.625, arial), standardPixels(arial), standardPixels()]).toEqual([72, 85, 72, 64])
    for (const digit of [5, 6, 7, 8, 11]) for (let px = 0; px < 600; px++) expect(charsToPixels(pixelsToChars(px, digit), digit)).toBe(px)
  })
  it('round-trips every border style, row/column default styles, and default font', async () => {
    const wb = new Workbook(), s = wb.sheets[0]
    const borders: BorderStyle[] = ['thin', 'medium', 'thick', 'dashed', 'dotted', 'double', 'hair', 'mediumDashed', 'dashDot', 'mediumDashDot', 'dashDotDot', 'mediumDashDotDot', 'slantDashDot']
    borders.forEach((style, i) => applyFormat(wb, s.id, range(formatAddress({ row: i, col: 0 })), { border: { bottom: { style, color: '#008080' } } }))
    wb.setRowStyle(s.id, 20, wb.styles.intern({ font: { bold: true } }))
    wb.setColStyle(s.id, 4, wb.styles.intern({ numberFormat: '0.000' }))
    wb.setWorkbookProps({ ...wb.props, defaultFont: { name: 'Aptos', size: 12 } })
    const read = await importXlsx(await exportXlsx(wb)), t = read.sheets[0]
    borders.forEach((style, i) => expect(read.styles.get(t.getCell(i, 0)?.styleId).border?.bottom?.style).toBe(style))
    expect(read.styles.get(t.rowStyles.get(20)).font?.bold).toBe(true)
    expect(read.styles.get(t.colStyles.get(4)).numberFormat).toBe('0.000')
    expect(read.props.defaultFont).toEqual({ name: 'Aptos', size: 12 })
  })
  it('preserves formula, numeric, boolean and internal hyperlinks without turning values into strings', async () => {
    const wb = new Workbook(), s = wb.sheets[0]
    wb.setCell(s.id, 0, 0, { value: 42 })
    wb.setCell(s.id, 1, 0, { value: true })
    wb.setCell(s.id, 2, 0, { value: 84, formula: 'A1*2' })
    for (let row = 0; row < 3; row++) wb.setHyperlink(s.id, row, 0, { target: row === 1 ? '#Sheet1!A1' : 'https://example.com', tooltip: 'Go' })
    const bytes = await exportXlsx(wb), read = await importXlsx(bytes), t = read.sheets[0]
    expect(t.getValue(0, 0)).toBe(42)
    expect(t.getValue(1, 0)).toBe(true)
    expect(t.getCell(2, 0)).toMatchObject({ value: 84, formula: 'A1*2' })
    expect(t.hyperlinks.get(cellKey(1, 0))?.target).toBe('#Sheet1!A1')
    expect(t.hyperlinks.get(cellKey(2, 0))?.target).toBe('https://example.com')
  })
  it('does not let stale metadata undo edits made by another spreadsheet application', async () => {
    const wb = new Workbook(), s = wb.sheets[0]
    wb.setWorkbookProps({ ...wb.props, title: 'Original' })
    wb.setSheetProp(s.id, 'dataValidations', [{ id: 'old', ranges: [range('A1')], type: 'whole', formulas: ['1', '10'], operator: 'between' }])
    wb.setComment(s.id, 0, 1, { text: 'Original note', author: 'Ada' })
    const bytes = await exportXlsx(wb), xml = await openXml(bytes)
    const sheetPath = xml.sheets[0].path, sheetXml = await xml.zip.file(sheetPath)!.async('string')
    xml.zip.file(sheetPath, sheetXml.replace('<formula2>10</formula2>', '<formula2>20</formula2>'))
    const properties = await xml.zip.file('docProps/core.xml')!.async('string')
    xml.zip.file('docProps/core.xml', properties.replace('Original', 'Changed'))
    const read = await importXlsx(await xml.zip.generateAsync({ type: 'uint8array' }))
    expect(read.props.title).toBe('Changed')
    expect(read.sheets[0].props.dataValidations[0].formulas).toEqual(['1', '20'])
  })
})
