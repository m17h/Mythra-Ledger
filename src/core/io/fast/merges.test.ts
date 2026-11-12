import { expect, it } from 'vitest'
import JSZip from 'jszip'
import { Workbook } from '../../model/workbook'
import { parseRange } from '../../model/address'
import { exportXlsx } from '../xlsx'
import { importXlsxFast } from '../fastImport'
import { removeMergeFollowers } from './merges'

it('visits stored cells, not the five-million-coordinate merged rectangle, and yields', async () => {
  const wb = new Workbook(), sheet = wb.sheets[0]
  sheet.loadCells(Array.from({ length: 10000 }, (_, i) => i * 16384), Array.from({ length: 10000 }, (_, i) => ({ value: i })))
  let painted = false
  const timer = setTimeout(() => { painted = true }, 0)
  const stats = await removeMergeFollowers(sheet, [parseRange('A1:ALL5000')!], { budgetMs: 0 })
  clearTimeout(timer)
  expect(stats.visited).toBe(10000)
  expect(stats.yields).toBeGreaterThan(0)
  expect(painted).toBe(true)
  expect(sheet.getValue(0, 0)).toBe(0)
  expect(sheet.getValue(1, 0)).toBeNull()
  expect(sheet.getValue(5000, 0)).toBe(5000)
})
it('imports a sparse whole-sheet merge without expanding ExcelJS cells', async () => {
  const wb = new Workbook(); wb.setCell(wb.sheets[0].id, 0, 0, { value: 1 })
  const zip = await JSZip.loadAsync(await exportXlsx(wb))
  zip.file('xl/worksheets/sheet1.xml', '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>2</v></c></row></sheetData><mergeCells count="1"><mergeCell ref="A1:XFD1048576"/></mergeCells></worksheet>')
  const result = await importXlsxFast(await zip.generateAsync({ type: 'uint8array' }))
  expect(result.sheets[0].cells.size).toBe(1)
  expect(result.sheets[0].props.merges).toEqual([parseRange('A1:XFD1048576')])
})
