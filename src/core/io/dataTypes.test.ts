import { beforeAll, describe, expect, it } from 'vitest'
import * as cmd from '../commands'
import { createEngine } from '../engine'
import { pictureValue, type CellValue } from '../model/types'
import { Workbook } from '../model/workbook'
import { localAddress } from '../online/pictures'
import { dataTypesFile } from './dataTypes.fixture'
import { importXlsxFast } from './fastImport'
import { saveLosses } from './preserve'
import { Package, zipFiles } from './preserve/fixture'
import { exportLeanPackage } from './save/prepare'
import { exportXlsx, importXlsx } from './xlsx'

const PNG2 = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=='
const join = (d: Uint8Array | Uint8Array[]) => (Array.isArray(d) ? Uint8Array.from(d.flatMap((x) => [...x])) : d)
const lean = async (wb: Workbook) => zipFiles(Object.fromEntries((await exportLeanPackage(wb)).map((p) => [p.name, join(p.data)])))
let file: Uint8Array
beforeAll(async () => {
  const wb = new Workbook()
  file = await dataTypesFile(await exportXlsx(wb))
})
const shown = (v: CellValue | undefined) => (v && typeof v === 'object' ? v.data?.text ?? (v.picture ? 'picture' : v.code) : v)
const open = async (read: (b: Uint8Array) => Promise<Workbook>, bytes = file) => { const wb = await read(bytes); if (!wb.engine) createEngine(wb); return wb }
const at = (wb: Workbook, row: number, col: number, sheet = 0) => wb.sheets[sheet].getValue(row, col)
/** Name and price that Excel finds for a cell of the saved file. */
async function stock(bytes: Uint8Array, ref: string, sheet = 'Sheet1') {
  const p = await Package.open(bytes)
  expect(p.problems()).toEqual([])
  const vm = Number(new RegExp(`<c r="${ref}"[^>]*\\bvm="(\\d+)"`).exec(p.sheet(sheet))?.[1])
  const all = (xml: string, tag: string) => xml.match(new RegExp(`<${tag}[ >][\\s\\S]*?</${tag}>|<${tag}[^>]*/>`, 'g')) ?? []
  const meta = p.text.get('xl/metadata.xml')!, rich = [...meta.matchAll(/<futureMetadata name="(\w+)"[\s\S]*?<\/futureMetadata>/g)].find((m) => m[1] === 'XLRICHVALUE')?.[0]
  const bk = all((/<valueMetadata[\s\S]*<\/valueMetadata>/.exec(meta)?.[0] ?? '').replace(/^<valueMetadata[^>]*>/, ''), 'bk')[vm - 1]
  const type = [...meta.matchAll(/<metadataType name="(\w+)"/g)].map((m) => m[1]).indexOf('XLRICHVALUE') + 1
  expect(Number(/\bt="(\d+)"/.exec(bk)![1])).toBe(type)
  const row = Number(/\bi="(\d+)"/.exec((rich?.match(/<bk>[\s\S]*?<\/bk>/g) ?? [])[Number(/\bv="(\d+)"/.exec(bk)![1])]!)![1])
  const rows = all((p.find(/richData\/rdrichvalue\.xml/) ?? '').replace(/^[\s\S]*?<rvData[^>]*>/, ''), 'rv')
  return { rows, row: rows[row], core: rows[Number(/<v>(\d+)<\/v>/.exec(rows[row])?.[1])], package: p }
}

describe('linked data types (stocks, places)', () => {
  for (const [i, read] of Object.entries({ classic: importXlsx, fast: importXlsxFast })) for (const [e, write] of Object.entries({ classic: exportXlsx, lean })) it(`stay what they are (${i} import, ${e} export)`, async () => {
    let wb = await open(read)
    for (let round = 0; round < 2; round++) {
      expect([shown(at(wb, 0, 0)), shown(at(wb, 1, 0)), at(wb, 0, 1), shown(at(wb, 0, 3))]).toEqual(['Contoso Ltd (XTST:CTSO)', 'Fabrikam Inc (XTST:FBKM)', 42.5, 'picture'])
      expect(await saveLosses(wb)).toEqual([])
      const saved = await write(wb), a = await stock(saved, 'A1'), b = await stock(saved, 'A2')
      expect(a.core).toContain('Contoso')
      expect(b.core).toContain('Fabrikam')
      expect(a.rows).toHaveLength(7) // nothing piles up
      expect(a.package.names(/xl\/media\//)).toHaveLength(1)
      wb = await open(read, saved)
    }
  })

  it('go along when their cells are copied, sorted, moved and used', async () => {
    const wb = await open(importXlsxFast), id = wb.sheets[0].id
    cmd.sortRange(wb, id, { start: { row: 0, col: 0 }, end: { row: 1, col: 0 } }, [{ col: 0, descending: true }])
    expect(shown(at(wb, 0, 0))).toMatch(/^Fabrikam/)
    cmd.insertRows(wb, id, 0, 2)
    cmd.setCellInput(wb, id, 5, 0, '=A3')
    cmd.setCellInput(wb, id, 6, 0, '=FIELDVALUE(A3,"employees")')
    cmd.setCellInput(wb, id, 7, 0, '=FIELDVALUE(A3,"Price")*2')
    cmd.setCellInput(wb, id, 8, 0, '=A3+1')
    cmd.setCellInput(wb, id, 9, 0, '=FIELDVALUE(A3,"Nothing")')
    cmd.setCellInput(wb, id, 10, 0, '=SORT({2;1})')
    cmd.setCellInput(wb, id, 12, 1, '=_xlfn._FV(A3,"Price")')
    expect(at(wb, 12, 1)).toBe(8.25)
    expect([shown(at(wb, 5, 0)), at(wb, 6, 0), at(wb, 7, 0), shown(at(wb, 8, 0)), shown(at(wb, 9, 0))]).toEqual(['Fabrikam Inc (XTST:FBKM)', 90, 16.5, '#VALUE!', '#VALUE!'])
    cmd.duplicateSheet(wb, id)
    const src = localAddress(PNG2)
    wb.online.pictures.set(src, PNG2)
    wb.transact('picture', () => wb.setCell(id, 0, 6, { value: pictureValue({ src, alt: 'New', sizing: 0 }) }))
    const saved = await exportXlsx(wb)
    expect((await stock(saved, 'A3')).core).toContain('Fabrikam')
    expect((await stock(saved, 'A6')).core).toContain('Fabrikam')
    expect((await stock(saved, 'A4', wb.sheets[1].name)).core).toContain('Contoso')
    const p = (await stock(saved, 'G1')).package
    expect(p.sheet('Sheet1')).toContain('<f>_FV(A3,&quot;Price&quot;)</f>')
    expect(p.sheet('Sheet1')).toContain('<f>_xlfn._FV(A3,&quot;Price&quot;)</f>')
    expect((await stock(saved, 'G1')).row).toContain('<v>1</v><v>5</v><v>New</v>')
    expect(p.text.get('xl/metadata.xml')).toContain('XLDAPR')
    const back = await open(importXlsxFast, saved)
    expect([shown(at(back, 2, 0)), shown(at(back, 5, 0)), at(back, 6, 0), at(back, 10, 0), at(back, 11, 0), shown(at(back, 0, 6)), shown(at(back, 2, 3))]).toEqual(['Fabrikam Inc (XTST:FBKM)', 'Fabrikam Inc (XTST:FBKM)', 90, 1, 2, 'picture', 'picture'])
    expect(back.online.pictures.get(src)).toBe(PNG2)
  })

  it('are text in a workbook that does not have them', async () => {
    const wb = await open(importXlsxFast), other = new Workbook()
    other.transact('x', () => other.setCell(other.sheets[0].id, 0, 0, { value: at(wb, 0, 0)! }))
    const back = await importXlsxFast(await lean(other))
    expect(at(back, 0, 0)).toBe('Contoso Ltd (XTST:CTSO)')
  })
})
