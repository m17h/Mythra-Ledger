/** Errors a file cannot hold must not end up in one: Excel then calls the whole file damaged. */
import { describe, expect, it } from 'vitest'
import { Workbook } from '../model/workbook'
import { createEngine } from '../engine'
import * as cmd from '../commands'
import { setLoadHint } from '../engine/loadhints'
import { exportLeanPackage } from './save/prepare'
import { exportXlsx, importXlsx } from './xlsx'
import { importXlsxFast } from './fastImport'
import { sparklinesFromXml, sparklinesToXml } from './sparklinesXml'
import { Package, zipFiles } from './preserve/fixture'

const concat = (d: Uint8Array | Uint8Array[]) => (Array.isArray(d) ? new Uint8Array(d.flatMap((x) => [...x])) : d)
const lean = async (wb: Workbook) => zipFiles(Object.fromEntries((await exportLeanPackage(wb)).map((p) => [p.name, concat(p.data)])))

describe('errors files have no value for', () => {
  for (const [name, write] of Object.entries({ classic: exportXlsx, lean })) it(`leaves them out and calculates them again (${name})`, async () => {
    const wb = new Workbook(), s = wb.sheets[0]
    createEngine(wb)
    cmd.setRangeInputs(wb, s.id, { row: 0, col: 0 }, [['=SEQUENCE(3)', '=IFERROR(A1,"blocked")', '#SPILL!', '=1/0'], ['x', '', '', '']])
    expect(s.getValue(0, 0)).toMatchObject({ code: '#SPILL!' })
    const bytes = await write(wb)
    const xml = (await Package.open(bytes)).sheet(s.name)
    expect(xml).not.toContain('#SPILL!')
    expect(xml).toMatch(/<c r="A1"[^>]*cm="1"[^>]*><f [^>]*>_xlfn.SEQUENCE\(3\)<\/f><\/c>/)
    expect(xml).toMatch(/<c r="C1" t="e"><v>#VALUE!<\/v><\/c>/)
    expect(xml).toContain('<v>#DIV/0!</v>')
    for (const read of [importXlsx, importXlsxFast]) {
      const back = await read(bytes)
      setLoadHint(back, { trustCachedValues: true })
      createEngine(back)
      expect(back.sheets[0].getValue(0, 0)).toMatchObject({ code: '#SPILL!' })
      expect(back.sheets[0].getValue(0, 1)).toBe('blocked')
    }
  })

  it('leaves the source out of a sparkline whose data is gone', () => {
    const xml = sparklinesToXml([{ id: 's', type: 'line', sparklines: [{ location: { row: 0, col: 3 }, source: 'Data!#REF!' }] }])
    expect(xml).toContain('<x14:sparkline><xm:sqref>D1</xm:sqref></x14:sparkline>')
    expect(sparklinesFromXml(xml, () => undefined)[0].sparklines).toEqual([{ location: { row: 0, col: 3 }, source: '#REF!' }])
  })

  it('a duplicated sheet spills like its original', () => {
    const wb = new Workbook(), s = wb.sheets[0]
    createEngine(wb)
    cmd.setRangeInputs(wb, s.id, { row: 0, col: 0 }, [['=SEQUENCE(3)']])
    wb.transact('bold', () => wb.setCellStyleId(s.id, 1, 0, wb.styles.intern({ font: { bold: true } })))
    const copy = cmd.duplicateSheet(wb, s.id)
    expect([0, 1, 2].map((r) => copy.getValue(r, 0))).toEqual([1, 2, 3])
    expect(copy.getCell(1, 0)?.styleId).toBe(s.getCell(1, 0)?.styleId)
    expect(copy.getCell(1, 0)?.spillParent).toEqual({ row: 0, col: 0 })
  })
})
