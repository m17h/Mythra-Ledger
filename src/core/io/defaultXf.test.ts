import { expect, it } from 'vitest'
import JSZip from 'jszip'
import { Workbook } from '../model/workbook'
import { exportXlsx, importXlsx } from './xlsx'
import { importXlsxFast } from './fastImport'
import { materializeDefaultXf } from './defaultXf'

it('imports a date-formatted cellXfs[0], both explicit and implicit, in a 1904 workbook', async () => {
  const wb = new Workbook(), s = wb.sheets[0]
  wb.setCell(s.id, 0, 0, { value: 1 }); wb.setCell(s.id, 0, 1, { value: 2 })
  const zip = await JSZip.loadAsync(await exportXlsx(wb))
  zip.file('xl/styles.xml', '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs></styleSheet>')
  zip.file('xl/workbook.xml', (await zip.file('xl/workbook.xml')!.async('string')).replace(/<workbookPr[^>]*\/>/, '<workbookPr date1904="1"/>'))
  zip.file('xl/worksheets/sheet1.xml', '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" s="0"><v>1</v></c><c r="B1"><v>2</v></c></row></sheetData></worksheet>')
  const bytes = await zip.generateAsync({ type: 'uint8array' })
  for (const load of [importXlsx, importXlsxFast]) {
    const back = await load(bytes), sheet = back.sheets[0]
    expect(sheet.getValue(0, 0)).toBe(1463)
    expect(sheet.getValue(0, 1)).toBe(1464)
    expect(back.styles.get(sheet.styleIdAt(0, 0)).numberFormat).not.toBeUndefined()
  }
})
it('does not create per-cell styles for ordinary default XF zero', () => {
  expect(materializeDefaultXf('<styleSheet><cellXfs count="1"><xf fontId="0" fillId="0" borderId="0" numFmtId="0"/></cellXfs></styleSheet>').index).toBeUndefined()
})
