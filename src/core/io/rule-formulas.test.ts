import { describe, it, expect } from 'vitest'
import ExcelJS from 'exceljs/dist/exceljs.min.js'
import { Workbook } from '../model/workbook'
import { setSheetProps } from '../commands'
import { parseRange } from '../model/address'
import { exportXlsx, importXlsx } from './xlsx'
import { openXml } from './ooxml'

const r = (s: string) => parseRange(s)!
type AnyWs = { addConditionalFormatting(o: object): void; dataValidations: { add(range: string, rule: object): void } }

describe('conditional-format and validation formulas use Excel file prefixes', () => {
  it('writes _xlfn. prefixes for newer functions in CF and DV formulas', async () => {
    const wb = new Workbook()
    const s = wb.sheets[0]
    setSheetProps(wb, s.id, {
      conditionalFormats: [
        { id: 'a', ranges: [r('A1:A5')], priority: 1, rules: [{ type: 'expression', formula: 'XLOOKUP(A1,B:B,C:C)>0', style: { font: { bold: true } } }] },
        { id: 'b', ranges: [r('D1:D5')], priority: 2, rules: [{ type: 'cellIs', operator: 'greaterThan', values: ['MAXIFS(E:E,F:F,"x")'], style: { font: { italic: true } } }] }
      ],
      dataValidations: [
        { id: 'v', ranges: [r('G1:G5')], type: 'custom', formulas: ['TEXTJOIN(",",TRUE,G1:G2)<>""'], allowBlank: true },
        { id: 'w', ranges: [r('H1:H5')], type: 'whole', operator: 'between', formulas: ['1', '10'], allowBlank: true }
      ]
    })
    const xml = await openXml(await exportXlsx(wb))
    const sheetXml = await xml.zip.file(xml.sheets[0].path)!.async('string')
    expect(sheetXml).toContain('_xlfn.XLOOKUP(A1,B:B,C:C)&gt;0')
    expect(sheetXml).toContain('_xlfn.MAXIFS(')
    expect(sheetXml).toContain('_xlfn.TEXTJOIN(')
    expect(sheetXml).toContain('<formula1>1</formula1>')
    expect(sheetXml).toContain('<formula2>10</formula2>')
    // Cellar's own round trip keeps the plain names.
    const back = (await importXlsx(await exportXlsx(wb))).sheets[0].props
    expect(JSON.stringify(back)).not.toContain('_xlfn.')
  })

  it('strips _xlfn. prefixes from CF and DV formulas in Excel-authored files', async () => {
    const book = new ExcelJS.Workbook()
    const ws = book.addWorksheet('Sheet1') as unknown as AnyWs
    ws.addConditionalFormatting({ ref: 'A1:A5', rules: [{ type: 'expression', priority: 1, formulae: ['_xlfn.XLOOKUP(A1,B:B,C:C)>0'], style: { font: { bold: true } } }] })
    ws.dataValidations.add('G1:G5', { type: 'custom', allowBlank: true, formulae: ['_xlfn.TEXTJOIN(",",TRUE,G1:G2)<>""'] })
    const p = (await importXlsx(await book.xlsx.writeBuffer())).sheets[0].props
    const rule = p.conditionalFormats[0].rules[0]
    expect(rule.type === 'expression' && rule.formula).toBe('XLOOKUP(A1,B:B,C:C)>0')
    expect(p.dataValidations[0].formulas[0]).toBe('TEXTJOIN(",",TRUE,G1:G2)<>""')
  })
})
