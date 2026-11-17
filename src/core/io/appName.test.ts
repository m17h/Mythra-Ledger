import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { cellarWritten } from './xlsx'

const appXml = (name: string) => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>${name}</Application></Properties>`
async function writtenBy(name: string): Promise<boolean> {
  const zip = new JSZip()
  zip.file('docProps/app.xml', appXml(name))
  return cellarWritten(zip, { worksheets: [] })
}

describe('files written by this app (renamed Cellar -> Mythra Ledger)', () => {
  it('trusts workbooks stamped with either the old or the new app name', async () => {
    expect(await writtenBy('Mythra Ledger')).toBe(true)
    expect(await writtenBy('Cellar')).toBe(true)
  })
  it('does not trust other applications', async () => {
    expect(await writtenBy('Microsoft Excel')).toBe(false)
    expect(await writtenBy('Mythra Quill')).toBe(false)
  })
})
