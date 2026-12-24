import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { Workbook } from '../model'
import { importXlsxFast } from './fastImport'
import { exportLeanPackage } from './save/prepare'
import { zipFiles } from './preserve/fixture'
import { exportXlsx, importXlsx } from './xlsx'

const concat = (d: unknown): Uint8Array => Buffer.concat((Array.isArray(d) ? d : [d]) as Uint8Array[])
const SAVE = [['classic', exportXlsx], ['lean', async (wb: Workbook) => zipFiles(Object.fromEntries((await exportLeanPackage(wb)).map(p => [p.name, concat(p.data)])))]] as const
const LOAD = [['classic', importXlsx], ['fast', importXlsxFast]] as const
const sheetXml = async (b: Uint8Array): Promise<string> => (await JSZip.loadAsync(b)).file('xl/worksheets/sheet1.xml')!.async('string')

function book(font: string): Workbook {
  const wb = new Workbook(), s = wb.sheets[0]
  wb.setWorkbookProps({ ...wb.props, defaultFont: { name: font, size: 11 } })
  wb.setCell(s.id, 0, 0, { value: 1 })
  wb.setColWidth(s.id, 1, 110)
  wb.setColHidden(s.id, 3, true)
  return wb
}

describe.each(SAVE)('column widths, %s writer', (_s, save) => {
  it.each([['Calibri', 7], ['Arial', 8]])('are written as Excel counts them (%s)', async (font, digit) => {
    const bytes = new Uint8Array(await save(book(font)) as Uint8Array)
    const width = Number(/<col min="2"[^>]*\bwidth="([\d.]+)"/.exec(await sheetXml(bytes))![1])
    expect(Math.round(width * digit)).toBe(110)
    for (const [, load] of LOAD) {
      const s = (await load(bytes)).sheets[0]
      expect([...s.colWidths], 'a hidden column keeps the default width').toEqual([[1, 110]])
      expect([s.props.defaultColWidth, [...s.hiddenCols]]).toEqual([64, [3]])
    }
  })
})

describe.each(LOAD)('column widths, %s reader', (_l, load) => {
  it('files of older versions of the app, which counted differently, look as they did', async () => {
    const zip = await JSZip.loadAsync(await exportXlsx(book('Calibri')) as Uint8Array)
    let marked = 0
    for (const path of Object.keys(zip.files).filter(f => /sharedStrings|worksheets\/sheet/.test(f))) {
      const xml = await zip.file(path)!.async('string')
      const old = xml.replace(/("|&quot;)widths\1:1,/g, () => { marked++; return '' })
      zip.file(path, old.replace(/(<col min="2"[^>]*\bwidth=")[\d.]+/, '$115'))
    }
    expect(marked).toBeGreaterThan(0)
    const s = (await load(await zip.generateAsync({ type: 'uint8array' }))).sheets[0]
    expect(s.colWidths.get(1)).toBe(110)
  })
})
