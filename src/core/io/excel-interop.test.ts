import { describe, it, expect } from 'vitest'
import { Workbook } from '../model/workbook'
import * as cmd from '../commands'
import { createEngine } from '../engine'
import { exportXlsx, importXlsx } from './xlsx'
import { openXml } from './ooxml'
import { importCsv, exportCsv } from './csv'

async function sheetXml(bytes: Uint8Array, i = 0) {
  const x = await openXml(bytes)
  return x.zip.file(x.sheets[i].path)!.async('string')
}

describe('Excel interop: xlsx and CSV', () => {
  it('future functions get _xlfn on export and round-trip', async () => {
    const wb = new Workbook()
    createEngine(wb)
    const s = wb.sheets[0]
    cmd.setRangeInputs(wb, s.id, { row: 0, col: 0 }, [[1, 2, 3]])
    cmd.setCellInput(wb, s.id, 1, 0, '=XLOOKUP(2,A1:C1,A1:C1)')
    cmd.setCellInput(wb, s.id, 1, 1, '=IFS(A1>0,"pos",TRUE,"neg")')
    cmd.setCellInput(wb, s.id, 1, 2, '=TEXTJOIN(",",TRUE,A1:C1)&"XLOOKUP("')
    cmd.setCellInput(wb, s.id, 1, 3, '=LET(x,2,x*A1)')
    cmd.setCellInput(wb, s.id, 1, 4, '=STDEV.S(A1:C1)')
    const bytes = await exportXlsx(wb)
    const xml = await sheetXml(bytes)
    expect(xml).toContain('_xlfn.XLOOKUP(2,A1:C1,A1:C1)')
    expect(xml).toContain('_xlfn.IFS(')
    expect(xml).toContain('_xlfn.TEXTJOIN(&quot;,&quot;,TRUE,A1:C1)&amp;&quot;XLOOKUP(&quot;')
    expect(xml).toContain('_xlfn.LET(_xlpm.x,2,_xlpm.x*A1)')
    expect(xml).toContain('_xlfn.STDEV.S(')
    const back = await importXlsx(bytes)
    const t = back.sheets[0]
    expect(t.getCell(1, 0)!.formula).toBe('XLOOKUP(2,A1:C1,A1:C1)')
    expect(t.getCell(1, 3)!.formula).toBe('LET(x,2,x*A1)')
    expect(t.getCell(1, 2)!.formula).toBe('TEXTJOIN(",",TRUE,A1:C1)&"XLOOKUP("')
  })

  it('round-trips dates, times, sheet names with spaces, cross-sheet formulas', async () => {
    const wb = new Workbook()
    createEngine(wb)
    cmd.addSheet(wb, "My Data")
    const s = wb.sheets[0], d = wb.sheets[1]
    cmd.setCellInput(wb, d.id, 0, 0, '5')
    cmd.setCellInput(wb, s.id, 0, 0, "='My Data'!A1*2")
    cmd.setCellInput(wb, s.id, 1, 0, '1/5/2024')
    cmd.setCellInput(wb, s.id, 2, 0, '1/5/2024 13:45')
    cmd.setCellInput(wb, s.id, 3, 0, '12:30 PM')
    cmd.setCellInput(wb, s.id, 4, 0, '=""')
    cmd.setCellInput(wb, s.id, 5, 0, '=A1>5')
    cmd.setCellInput(wb, s.id, 6, 0, '=1/0')
    cmd.setCellInput(wb, s.id, 7, 0, '="text"')
    cmd.setCellInput(wb, s.id, 8, 0, '$1,234.50')
    cmd.setCellInput(wb, s.id, 9, 0, '15%')
    const bytes = await exportXlsx(wb)
    const back = await importXlsx(bytes)
    const t = back.sheets[0]
    const fmt = (r: number) => back.styles.get(t.styleIdAt(r, 0)).numberFormat
    expect(t.getCell(0, 0)).toMatchObject({ formula: "'My Data'!A1*2", value: 10 })
    expect(t.getValue(1, 0)).toBe(45296)
    expect(fmt(1)).toBe(wb.styles.get(s.styleIdAt(1, 0)).numberFormat)
    expect(t.getValue(2, 0)).toBeCloseTo(45296 + 13.75 / 24, 9)
    expect(t.getValue(3, 0)).toBeCloseTo(0.5208333333, 9)
    expect(fmt(3)).toBe(wb.styles.get(s.styleIdAt(3, 0)).numberFormat)
    expect(t.getCell(4, 0)).toMatchObject({ formula: '""', value: '' })
    expect(t.getCell(5, 0)).toMatchObject({ formula: 'A1>5', value: true })
    expect(t.getCell(6, 0)).toMatchObject({ formula: '1/0', value: { type: 'error', code: '#DIV/0!' } })
    expect(t.getCell(7, 0)).toMatchObject({ formula: '"text"', value: 'text' })
    expect(t.getValue(8, 0)).toBe(1234.5)
    expect(fmt(8)).toBe(wb.styles.get(s.styleIdAt(8, 0)).numberFormat)
    expect(t.getValue(9, 0)).toBe(0.15)
  })

  it('round-trips spilled arrays without #SPILL!', async () => {
    const wb = new Workbook()
    createEngine(wb)
    const s = wb.sheets[0]
    cmd.setCellInput(wb, s.id, 0, 0, '=SEQUENCE(3)')
    cmd.setCellInput(wb, s.id, 0, 1, '=SUM(A1#)')
    const back = await importXlsx(await exportXlsx(wb))
    createEngine(back)
    const t = back.sheets[0]
    expect(t.getValue(2, 0)).toBe(3)
    expect(t.getValue(0, 1)).toBe(6)
  })

  it('CSV edge cases', () => {
    const wb = importCsv('id,zip,amount,date\r\n1,00501,"1,234.50",2024-01-05\r\n')
    const s = wb.sheets[0]
    expect(s.getValue(1, 2)).toBe(1234.5)
    expect(exportCsv(wb)).toContain('"1,234.50"')
  })

  it('CSV decodes Windows-1252 (Excel "CSV" save) and UTF-16 bytes', () => {
    const cp1252 = new Uint8Array([0x63, 0x61, 0x66, 0xe9, 0x2c, 0x31, 0x0d, 0x0a]) // "café,1"
    expect(importCsv(cp1252).sheets[0].getValue(0, 0)).toBe('café')
    const text = '﻿naïve\t2\r\n'
    const u16 = new Uint8Array(text.length * 2)
    for (let i = 0; i < text.length; i++) { u16[i * 2] = text.charCodeAt(i) & 255; u16[i * 2 + 1] = text.charCodeAt(i) >> 8 }
    const t = importCsv(u16).sheets[0]
    expect(t.getValue(0, 0)).toBe('naïve')
    expect(t.getValue(0, 1)).toBe(2)
  })

  it('CSV is lenient with stray quotes like Excel', () => {
    const t = importCsv('a,"b"c,d\r\n5" pipe,"x""y"\r\n').sheets[0]
    expect(t.getValue(0, 1)).toBe('bc')
    expect(t.getValue(0, 2)).toBe('d')
    expect(t.getValue(1, 0)).toBe('5" pipe')
    expect(t.getValue(1, 1)).toBe('x"y')
  })
})

describe('builtin numFmt ids from Excel files', () => {
  it('maps ids 14/22/44/49 (stored without a numFmt entry) to Excel formats', async () => {
    const ExcelJS = (await import('exceljs/dist/exceljs.min.js')).default
    const JSZip = (await import('jszip')).default
    const x = new ExcelJS.Workbook()
    const ws = x.addWorksheet('Sheet1')
    const fmts = ['mm-dd-yy', '0', '0.00', '#,##0']
    fmts.forEach((f, i) => { const c = ws.getCell(1, i + 1); c.value = 45296.5; c.numFmt = f })
    const zip = await JSZip.loadAsync(new Uint8Array(await x.xlsx.writeBuffer()))
    let styles = await zip.file('xl/styles.xml')!.async('string')
    expect(styles).not.toContain('<numFmt ')
    styles = styles.replace(/numFmtId="1"/g, 'numFmtId="44"').replace(/numFmtId="2"/g, 'numFmtId="49"').replace(/numFmtId="3"/g, 'numFmtId="22"')
    zip.file('xl/styles.xml', styles)
    const wb = await importXlsx(await zip.generateAsync({ type: 'uint8array' }))
    const s = wb.sheets[0]
    const f = (c: number) => wb.styles.get(s.styleIdAt(0, c)).numberFormat
    expect(f(0)).toBe('m/d/yyyy')
    expect(f(1)).toBe('_("$"* #,##0.00_);_("$"* \\(#,##0.00\\);_("$"* "-"??_);_(@_)')
    expect(f(2)).toBe('@')
    expect(f(3)).toBe('m/d/yyyy h:mm')
    expect(s.getValue(0, 0)).toBe(45296.5)
  })
})

describe('dollar signs in user text survive xlsx export', () => {
  it('notes, names, filters and link tooltips containing $ before a quote or &', async () => {
    const wb = new Workbook(), s = wb.sheets[0]
    cmd.setRangeInputs(wb, s.id, { row: 0, col: 0 }, [['Item', 'Price'], ['a', 1], ['b', 2]])
    wb.setComment(s.id, 1, 0, { text: 'Price in "$"', author: 'Ada' })
    wb.setNames([{ name: 'Label', formula: '"$"&Sheet1!$B$2' }])
    wb.setHyperlink(s.id, 2, 0, { target: 'https://example.com/?a=1&b=$&c', tooltip: 'Cost <$&> "$"' })
    cmd.setSheetProps(wb, s.id, { autoFilter: { range: { start: { row: 0, col: 0 }, end: { row: 2, col: 1 } }, columns: { 0: { values: ['$&"x"'] } } } })
    const back = await importXlsx(await exportXlsx(wb)), t = back.sheets[0]
    expect([...t.comments.values()][0]?.text).toBe('Price in "$"')
    expect(back.names.find(n => n.name === 'Label')?.formula).toBe('"$"&Sheet1!$B$2')
    expect([...t.hyperlinks.values()][0]).toEqual({ target: 'https://example.com/?a=1&b=$&c', tooltip: 'Cost <$&> "$"' })
    expect(t.props.autoFilter?.columns[0]?.values).toEqual(['$&"x"'])
    expect(t.getValue(1, 1)).toBe(1)
  })
})
