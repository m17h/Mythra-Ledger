import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import * as cmd from '../commands'
import { addChartSheet } from '../commands/charts'
import { book } from '../engine/testutil'
import type { Workbook } from '../model/workbook'
import { importXlsx } from './index'
import { importXlsxFast } from './fastImport'
import { exportLeanPackage } from './save/prepare'
import { exportXlsx } from './xlsx'

/** A file of another program whose second sheet has this name. */
async function file(name: string): Promise<Uint8Array> {
  const { wb } = book({ A1: 1, B1: '=Placeholder!A1*2' }, ['Placeholder'])
  cmd.setCellInput(wb, wb.sheets[1].id, 0, 0, '21')
  const zip = await JSZip.loadAsync(await exportXlsx(wb)), quoted = `'${name.replace(/'/g, "''")}'!`
  for (const f of Object.keys(zip.files)) if (/\.xml$/.test(f)) {
    const xml = await zip.file(f)!.async('string')
    if (xml.includes('Placeholder')) zip.file(f, xml.replace(/Placeholder!/g, () => quoted).replace(/Placeholder/g, () => name))
  }
  return zip.generateAsync({ type: 'uint8array' })
}
const formula = (wb: Workbook): string | undefined => wb.sheets[0].getCell(0, 1)?.formula

describe('names of sheets in files', () => {
  it('opens a sheet called History, in both importers, and saves it with that name', async () => {
    const bytes = await file('History')
    for (const read of [importXlsxFast, importXlsx]) {
      const wb = await read(bytes.slice())
      expect(wb.sheets.map((s) => s.name)).toEqual(['Sheet1', 'History'])
      expect(formula(wb)).toMatch(/^'?History'?!A1\*2$/)
      const again = await importXlsx(await exportXlsx(wb))
      expect(again.sheets.map((s) => s.name)).toEqual(['Sheet1', 'History'])
      const zip = new JSZip()
      for (const p of await exportLeanPackage(wb)) zip.file(p.name, Array.isArray(p.data) ? Buffer.concat(p.data) : p.data)
      expect((await importXlsxFast(await zip.generateAsync({ type: 'uint8array' }))).sheets[1].name).toBe('History')
    }
  })
  it.each([
    ['A sheet name that is longer than thirty-one', 'more than 31'],
    ["Ann's'", 'apostrophe'],
    ['a:b', 'one of the characters'],
    ['sheet1', 'two sheets']
  ])('says why it does not open a sheet called %s', async (name, why) => {
    const bytes = await file(name)
    for (const read of [importXlsxFast, importXlsx]) await expect(read(bytes.slice())).rejects.toThrow(why)
  })
})

describe('the name History, as in Excel', () => {
  it('cannot be given to a sheet, but one that has it keeps it', async () => {
    const { wb } = book()
    const id = wb.sheets[0].id
    for (const name of ['History', 'history']) {
      expect(() => cmd.renameSheet(wb, id, name)).toThrow('reserves')
      expect(() => cmd.addSheet(wb, name)).toThrow('reserves')
    }
    const chart = { type: 'column', series: [] } as Parameters<typeof addChartSheet>[1]
    expect(() => addChartSheet(wb, chart, { name: 'History' })).toThrow('reserves')
    expect(cmd.uniqueSheetName(wb, 'History')).toBe('History (2)')
    const opened = await importXlsxFast(await file('History'))
    expect(cmd.validateSheetName(opened, 'History', opened.sheets[1].id)).toBeNull()
    expect(cmd.duplicateSheet(opened, opened.sheets[1].id).name).toBe('History (2)')
  })
})
