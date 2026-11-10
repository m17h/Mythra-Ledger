import { describe, it, expect } from 'vitest'
import ExcelJS from 'exceljs/dist/exceljs.min.js'
import { Workbook } from '../model/workbook'
import { setSheetProps } from '../commands'
import { parseRange } from '../model/address'
import { exportXlsx, importXlsx, listSourceFromFile, listSourceToFile } from './xlsx'
import { openXml } from './ooxml'

describe('list data-validation sources <-> OOXML', () => {
  it('converts between Cellar and file conventions', () => {
    expect(listSourceFromFile('"Yes,No"')).toBe('Yes,No')
    expect(listSourceFromFile('"say ""hi"",bye"')).toBe('say "hi",bye')
    expect(listSourceFromFile('$A$1:$A$5')).toBe('=$A$1:$A$5')
    expect(listSourceFromFile('Lists!$B$2:$B$9')).toBe('=Lists!$B$2:$B$9')
    expect(listSourceToFile('=$A$1:$A$5')).toBe('$A$1:$A$5')
    expect(listSourceToFile('Yes,No')).toBe('"Yes,No"')
    expect(listSourceToFile('"Yes,No"')).toBe('"Yes,No"')
  })

  it('imports range and literal lists from an Excel-authored file (no Cellar metadata)', async () => {
    const book = new ExcelJS.Workbook()
    const ws = book.addWorksheet('Sheet1') as unknown as { dataValidations: { add(range: string, rule: object): void } }
    ws.dataValidations.add('B1:B5', { type: 'list', allowBlank: true, formulae: ['$A$1:$A$3'] })
    ws.dataValidations.add('C1:C5', { type: 'list', allowBlank: true, formulae: ['"Yes,No"'] })
    const wb = await importXlsx(await book.xlsx.writeBuffer())
    const dvs = wb.sheets[0].props.dataValidations
    expect(dvs.map(d => d.formulas[0]).sort()).toEqual(['=$A$1:$A$3', 'Yes,No'])
  })

  it('exports Cellar lists in the form Excel expects', async () => {
    const wb = new Workbook()
    const s = wb.sheets[0]
    setSheetProps(wb, s.id, { dataValidations: [
      { id: 'a', ranges: [parseRange('B1:B5')!], type: 'list', formulas: ['=$A$1:$A$3'], allowBlank: true },
      { id: 'b', ranges: [parseRange('C1:C5')!], type: 'list', formulas: ['Yes,No'], allowBlank: true }
    ] })
    const xml = await openXml(await exportXlsx(wb))
    const sheetXml = await xml.zip.file(xml.sheets[0].path)!.async('string')
    expect(sheetXml).toContain('<formula1>$A$1:$A$3</formula1>')
    expect(sheetXml).toContain('<formula1>&quot;Yes,No&quot;</formula1>')
  })
})
