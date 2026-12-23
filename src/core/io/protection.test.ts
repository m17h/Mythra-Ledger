/** Protection in xlsx files, both ways. The XML follows files made by Excel. */
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import * as cmd from '../commands'
import { parseRange } from '../model/address'
import { Workbook } from '../model/workbook'
import { exportXlsx, importXlsx } from './xlsx'
import { importXlsxFast } from './fastImport'
import { exportLeanPackage } from './save/prepare'

const lean = async (wb: Workbook): Promise<Uint8Array> => {
  const zip = new JSZip()
  for (const p of await exportLeanPackage(wb)) zip.file(p.name, await new Blob((Array.isArray(p.data) ? p.data : [p.data]) as never[]).arrayBuffer())
  return zip.generateAsync({ type: 'uint8array' })
}
const importers = { classic: importXlsx, fast: importXlsxFast }
const exporters = { classic: exportXlsx, lean }
const part = async (bytes: Uint8Array, name: string) => (await (await JSZip.loadAsync(bytes)).file(name)?.async('string')) ?? ''
const R = (a: string) => parseRange(a)!
const each = (name: string, fn: (read: typeof importXlsx, write: typeof exportXlsx) => Promise<void>) => {
  for (const [i, read] of Object.entries(importers)) for (const [e, write] of Object.entries(exporters)) it(`${name} (${i} import, ${e} export)`, () => fn(read as typeof importXlsx, write as typeof exportXlsx))
}
const SHEET = '<sheetProtection algorithmName="SHA-512" hashValue="aGFzaA==" saltValue="c2FsdA==" spinCount="100000" sheet="1" objects="1" scenarios="1" formatCells="0" selectLockedCells="1"/><protectedRanges><protectedRange algorithmName="SHA-512" hashValue="eA==" saltValue="eQ==" spinCount="100000" sqref="A1:A3 C1" name="Plan" securityDescriptor="O:WDG:WDD:(A;;CC;;;WD)"/><protectedRange password="CBEB" sqref="B1" name="Old"/></protectedRanges>'
const BOOK = '<fileSharing readOnlyRecommended="1" userName="Ann &amp; Bo" algorithmName="SHA-512" hashValue="Zg==" saltValue="Zw==" spinCount="100000"/>'
const LOCK = '<workbookProtection workbookAlgorithmName="SHA-512" workbookHashValue="aA==" workbookSaltValue="aQ==" workbookSpinCount="100000" lockStructure="1" lockRevision="1"/>'

/** A plain file with the given pieces spliced in, as Excel would have them. */
async function file(sheet: string, sharing = '', lock = '', custom = ''): Promise<Uint8Array> {
  const wb = new Workbook()
  cmd.setRangeInputs(wb, wb.sheets[0].id, { row: 0, col: 0 }, [[1, 2, 3]])
  const zip = await JSZip.loadAsync(await exportXlsx(wb)), path = 'xl/worksheets/sheet1.xml'
  zip.file(path, (await zip.file(path)!.async('string')).replace('</sheetData>', '</sheetData>' + sheet))
  zip.file('xl/workbook.xml', (await zip.file('xl/workbook.xml')!.async('string')).replace('<workbookPr', sharing + '<workbookPr').replace('<sheets>', lock + '<sheets>'))
  if (custom) {
    zip.file('docProps/custom.xml', `<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">${custom}</Properties>`)
    zip.file('_rels/.rels', (await zip.file('_rels/.rels')!.async('string')).replace('</Relationships>', '<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties" Target="docProps/custom.xml"/></Relationships>'))
    zip.file('[Content_Types].xml', (await zip.file('[Content_Types].xml')!.async('string')).replace('</Types>', '<Override PartName="/docProps/custom.xml" ContentType="application/vnd.openxmlformats-officedocument.custom-properties+xml"/></Types>'))
  }
  return zip.generateAsync({ type: 'uint8array' })
}

describe('protection in files', { timeout: 60_000 }, () => {
  each('keeps every hash and permission as it was', async (read, write) => {
    const wb = await read(await file(SHEET, BOOK, LOCK))
    const p = wb.sheets[0].props
    expect(p.protection).toEqual({ enabled: true, password: { algorithm: 'SHA-512', hash: 'aGFzaA==', salt: 'c2FsdA==', spin: 100000 }, allowFormatCells: true, allowSelectLockedCells: false })
    expect(p.protectedRanges).toMatchObject([{ name: 'Plan', ranges: [R('A1:A3'), R('C1')] }, { name: 'Old', password: { legacy: 'CBEB' } }])
    expect(wb.props.protection).toMatchObject({ structure: true, extra: { lockRevision: '1' } })
    expect(wb.props.fileSharing).toMatchObject({ readOnlyRecommended: true, userName: 'Ann & Bo' })
    const bytes = await write(wb), sheet = await part(bytes, 'xl/worksheets/sheet1.xml'), book = await part(bytes, 'xl/workbook.xml')
    expect(sheet).toContain('</sheetData>' + SHEET)
    expect(book).toContain(BOOK + '<workbookPr')
    expect(book).toMatch(new RegExp(LOCK + '<(bookViews|sheets)'))
    // Nothing of it in the app's own metadata.
    const zip = await JSZip.loadAsync(bytes), all = (await Promise.all(zip.file(/^xl\/worksheets\/sheet2/).map((f) => f.async('string')))).join('')
    expect(all).toContain('Cellar metadata')
    expect(all).not.toMatch(/aGFzaA==|"password|Zg==/)
  })

  each('writes what was set here, and nothing once it is taken off', async (read, write) => {
    const wb = new Workbook(), id = wb.sheets[0].id
    cmd.setEditRanges(wb, id, [{ name: 'Mine', ranges: [R('B2:B4')] }])
    cmd.protectSheet(wb, id, ['allowSelectUnlockedCells', 'allowSort', 'allowEditObjects'])
    cmd.protectWorkbook(wb)
    cmd.setFileSharing(wb, { readOnlyRecommended: true })
    const bytes = await write(wb)
    expect(await part(bytes, 'xl/worksheets/sheet1.xml')).toContain('<sheetProtection sheet="1" scenarios="1" selectLockedCells="1" sort="0"/><protectedRanges><protectedRange sqref="B2:B4" name="Mine"/></protectedRanges>')
    expect(await part(bytes, 'xl/workbook.xml')).toContain('<workbookProtection lockStructure="1"/>')
    const back = await read(bytes)
    expect(back.sheets[0].props.protection).toEqual(wb.sheets[0].props.protection)
    expect(back.props.protection).toEqual({ structure: true })
    cmd.unprotectWorkbook(back)
    cmd.unprotectSheet(back, back.sheets[0].id)
    cmd.setEditRanges(back, back.sheets[0].id, [])
    cmd.setFileSharing(back, undefined)
    const plain = await write(back)
    expect(await part(plain, 'xl/worksheets/sheet1.xml')).not.toMatch(/protect/i)
    expect(await part(plain, 'xl/workbook.xml')).not.toMatch(/protect|fileSharing/i)
  })

  each('marks as final, beside other document properties', async (read, write) => {
    const wb = new Workbook()
    cmd.setFinal(wb, true)
    const back = await read(await write(wb))
    expect(back.props.final).toBe(true)
    cmd.setFinal(back, false)
    expect(await part(await write(back), 'docProps/custom.xml')).not.toContain('_MarkAsFinal')

    const other = '<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="Client"><vt:lpwstr>Ann</vt:lpwstr></property>'
    const theirs = await read(await file('', '', '', other + '<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="3" name="_MarkAsFinal"><vt:bool>true</vt:bool></property>'))
    expect(theirs.props.final).toBe(true)
    cmd.setFinal(theirs, false)
    const without = await write(theirs)
    expect(await part(without, 'docProps/custom.xml')).toContain(other)
    expect(await part(without, 'docProps/custom.xml')).not.toContain('_MarkAsFinal')
    const again = await read(without)
    expect(again.props.final).toBeUndefined()
    cmd.setFinal(again, true)
    expect(await part(await write(again), 'docProps/custom.xml')).toMatch(/name="Client".*pid="3" name="_MarkAsFinal"/)
  })
})
