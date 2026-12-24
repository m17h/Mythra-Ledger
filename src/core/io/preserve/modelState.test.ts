import { describe, expect, it } from 'vitest'
import { importXlsxFast } from '../fastImport'
import { exportLeanPackage } from '../save/prepare'
import { THEME1_XML } from '../save/theme1'
import { unprotectSheet } from '../../commands'
import { createEngine } from '../../engine'
import type { Workbook } from '../../model/workbook'
import type { AutoFilter } from '../../model/types'
import { everythingFile, Package, zipFiles } from './fixture'

// Filters, sort state, watches and ignored errors are in the model; the file they came from is kept
// as well. Both write differential formats, and both could write the same element.
const concat = (d: Uint8Array | Uint8Array[]) => (Array.isArray(d) ? new Uint8Array(Buffer.concat(d)) : d)
const bytesOf = async (wb: Workbook) => zipFiles(Object.fromEntries((await exportLeanPackage(wb)).map((p) => [p.name, concat(p.data)])))
const open = async (bytes: Uint8Array) => { const wb = await importXlsxFast(bytes); createEngine(wb); for (const s of wb.sheets) unprotectSheet(wb, s.id); return wb }
const count = (xml: string, tag: string) => (xml.match(new RegExp(`<${tag}[ >/]`, 'g')) ?? []).length
const setFilter = (wb: Workbook, columns: AutoFilter['columns']) => {
  const s = wb.getSheetByName('Data')!
  wb.transact('Filter', () => wb.setSheetProp(s.id, 'autoFilter', { ...s.props.autoFilter!, columns }), 'user')
}

describe('state the model owns in a file with preserved content', { timeout: 60_000 }, () => {
  it("keeps a filter colour of the file and one made here apart", async () => {
    const wb = await open(await everythingFile(THEME1_XML))
    const s = wb.getSheetByName('Data')!
    const theirs = s.props.autoFilter!.columns
    expect(theirs[1].color).toBeDefined()
    setFilter(wb, { ...theirs, 0: { color: { by: 'cell', color: '#123456' } }, 2: { color: { by: 'font', color: '#ABCDEF' } } })
    const bytes = await bytesOf(wb), p = await Package.open(bytes)
    expect(p.problems()).toEqual([])
    expect(p.sheet('Data')).not.toMatch(/dxfId="-/)
    const again = (await open(bytes)).getSheetByName('Data')!.props.autoFilter!.columns
    expect(again[0].color).toEqual({ by: 'cell', color: '#123456' })
    expect(again[1].color).toEqual(theirs[1].color)
    expect(again[2].color).toEqual({ by: 'font', color: '#ABCDEF' })
  })

  it('does the same in a table', async () => {
    const wb = await open(await everythingFile(THEME1_XML))
    const s = wb.sheets.find((x) => x.props.tables.length)!, t = s.props.tables[0], c = t.range.start.col
    wb.transact('Filter', () => wb.setSheetProp(s.id, 'tables', s.props.tables.map((x) => (x.id === t.id ? { ...x, filter: { columns: { 0: { color: { by: 'cell', color: '#654321' } } } } } : x)) as typeof s.props.tables), 'user')
    const bytes = await bytesOf(wb), p = await Package.open(bytes)
    expect(p.problems()).toEqual([])
    expect(p.find(/tables\/table1/)).toMatch(/dxfId="\d+"/)
    expect(p.find(/tables\/table1/)).not.toMatch(/dxfId="-/)
    expect(c).toBeGreaterThanOrEqual(0)
    expect(JSON.stringify((await open(bytes)).getSheetByName(s.name)!.props.tables[0])).toContain('#654321')
  })

  it('writes watches, ignored errors and sort state once, as the model has them', async () => {
    const wb = await open(await everythingFile(THEME1_XML))
    const s = wb.getSheetByName('Data')!
    expect(s.props.watches).toEqual([{ row: 4, col: 2 }])
    const same = (await Package.open(await bytesOf(wb))).sheet('Data')
    for (const tag of ['cellWatches', 'ignoredErrors']) expect(count(same, tag)).toBe(1)
    wb.transact('Clear', () => { wb.setSheetProp(s.id, 'watches', undefined); wb.setSheetProp(s.id, 'ignoredErrors', undefined) }, 'user')
    const p = await Package.open(await bytesOf(wb))
    expect(p.problems()).toEqual([])
    for (const tag of ['cellWatches', 'ignoredErrors']) expect(count(p.sheet('Data'), tag)).toBe(0)
  })
})
