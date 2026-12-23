/** Data tables, scenarios and Solver models in xlsx files, both ways. The XML follows files made by Excel. */
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import * as cmd from '../commands'
import { Workbook } from '../model/workbook'
import { createEngine } from '../engine'
import { parseAddress, parseRange } from '../model/address'
import { exportXlsx, importXlsx } from './xlsx'
import { importXlsxFast } from './fastImport'
import { exportLeanPackage } from './save/prepare'

const lean = async (wb: Workbook): Promise<Uint8Array> => {
  const zip = new JSZip()
  for (const p of await exportLeanPackage(wb)) {
    const list = Array.isArray(p.data) ? p.data : [p.data]
    zip.file(p.name, await new Blob(list as never[]).arrayBuffer())
  }
  return zip.generateAsync({ type: 'uint8array' })
}
const importers = { classic: importXlsx, fast: importXlsxFast }
const exporters = { classic: exportXlsx, lean }
const part = async (bytes: Uint8Array, name: string) => (await (await JSZip.loadAsync(bytes)).file(name)?.async('string')) ?? ''
const R = (a: string) => parseRange(a)!, A = (a: string) => parseAddress(a)!
const each = (name: string, fn: (read: typeof importXlsx, write: typeof exportXlsx) => Promise<void>) => {
  for (const [i, read] of Object.entries(importers)) for (const [e, write] of Object.entries(exporters)) it(`${name} (${i} import, ${e} export)`, () => fn(read as typeof importXlsx, write as typeof exportXlsx))
}
const values = (wb: Workbook, a: string, sheet = 0) => {
  const r = R(a)
  return Array.from({ length: r.end.row - r.start.row + 1 }, (_, i) => Array.from({ length: r.end.col - r.start.col + 1 }, (_, j) => wb.sheets[sheet].getValue(r.start.row + i, r.start.col + j)))
}

function tables(): Workbook {
  const wb = new Workbook()
  createEngine(wb)
  const id = wb.sheets[0].id
  cmd.setRangeInputs(wb, id, A('A1'), [[2], [3], ['=A1*A2'], ['=IF(A1>2,"big","small")']])
  cmd.setRangeInputs(wb, id, A('C1'), [[null, '=A3', '=A4', '=1/(A1-3)'], [1], [3]])
  cmd.createDataTable(wb, id, R('C1:F3'), { col: A('A1') })
  cmd.setRangeInputs(wb, id, A('C5'), [['=A3', 10, 20], [1], [2]])
  cmd.createDataTable(wb, id, R('C5:E7'), { row: A('A1'), col: A('A2') })
  cmd.setRangeInputs(wb, id, A('H1'), [[null, 5, 6], ['=A3']])
  cmd.createDataTable(wb, id, R('H1:J2'), { row: A('A2') })
  cmd.formatRange(wb, id, R('D2:D3'), { numberFormat: '0.00' })
  return wb
}

describe('data tables in files', { timeout: 60_000 }, () => {
  each('keeps them', async (read, write) => {
    const wb = tables()
    wb.setWorkbookProps({ ...wb.props, calcMode: 'autoNoTable' })
    const bytes = await write(wb)
    const xml = await part(bytes, 'xl/worksheets/sheet1.xml')
    expect(xml).toMatch(/<c r="D2"[^>]*><f t="dataTable" ref="D2:F3" dt2D="0" dtr="0" r1="A1"\/><v>3<\/v><\/c>/)
    expect(xml).toContain('<f t="dataTable" ref="D6:E7" dt2D="1" dtr="1" r1="A1" r2="A2"/>')
    expect(xml).toContain('<f t="dataTable" ref="I2:J2" dt2D="0" dtr="1" r1="A2"/>')
    expect(xml).not.toContain('TABLE(')
    expect(xml).toMatch(/<c r="E3"[^>]*t="str"[^>]*><v>big<\/v><\/c>/)
    expect(xml).toMatch(/<c r="F3"[^>]*t="e"[^>]*><v>#DIV\/0!<\/v><\/c>/)
    expect(await part(bytes, 'xl/workbook.xml')).toContain('calcMode="autoNoTable"')
    const back = await read(bytes)
    expect(back.props.calcMode).toBe('autoNoTable')
    const s = back.sheets[0]
    expect(s.getCell(2, 5)).toMatchObject({ formula: 'TABLE(,A1)', arrayRange: R('D2:F3') })
    expect(back.styles.get(s.getCell(2, 3)!.styleId!).numberFormat).toBe('0.00')
    const want = values(wb, 'C1:J7')
    expect(values(back, 'C1:J7')).toEqual(want)
    createEngine(back)
    back.setWorkbookProps({ ...back.props, calcMode: 'automatic' })
    expect(values(back, 'C1:J7')).toEqual(want)
    cmd.setCellInput(back, s.id, 1, 0, '4')
    expect(values(back, 'D2:D3')).toEqual([[4], [12]])
    expect(values(back, 'D6:E7')).toEqual([[10, 20], [20, 40]])
  })

  for (const [name, read] of Object.entries(importers)) it(`reads what Excel writes (${name})`, async () => {
    const zip = await JSZip.loadAsync(await exportXlsx(tables()))
    const path = 'xl/worksheets/sheet1.xml', xml = await zip.file(path)!.async('string')
    zip.file(path, xml.replace(/<sheetData>[\s\S]*<\/sheetData>/, `<sheetData><row r="1"><c r="A1"><v>2</v></c><c r="D1"><f>A1*2</f><v>4</v></c></row>
      <row r="2"><c r="C2"><v>7</v></c><c r="D2"><f t="dataTable" ref="D2:D3" dt2D="0" dtr="0" r1="A1" ca="1"/><v>14</v></c><c r="F2" t="e"><f t="dataTable" ref="F2:F3" dt2D="0" dtr="0" del1="1" r1="A1"/><v>#REF!</v></c></row>
      <row r="3"><c r="C3"><v>8</v></c><c r="D3"><v>16</v></c><c r="F3" t="e"><v>#REF!</v></c></row></sheetData>`))
    const wb = await read(await zip.generateAsync({ type: 'uint8array' }))
    const s = wb.sheets[0]
    expect([s.getCell(1, 3), s.getCell(2, 3)]).toMatchObject([{ formula: 'TABLE(,A1)', value: 14 }, { formula: 'TABLE(,A1)', value: 16, arrayRange: R('D2:D3') }])
    expect(s.getCell(2, 5)).toMatchObject({ formula: 'TABLE(,#REF!)', value: { code: '#REF!' } })
    createEngine(wb)
    cmd.setCellInput(wb, s.id, 1, 2, '9')
    expect(values(wb, 'D2:D3')).toEqual([[18], [16]])
    const again = await part(await lean(wb), path)
    expect(again).toContain('<f t="dataTable" ref="F2:F3" dt2D="0" dtr="0" del1="1" r1="A1"/><v>#REF!</v>')
  })
})

describe('scenarios and hidden names in files', { timeout: 60_000 }, () => {
  each('keeps them', async (read, write) => {
    const wb = tables(), id = wb.sheets[0].id
    cmd.addScenario(wb, id, { name: 'Best & "worst"', cells: [{ row: 0, col: 0, value: 150 }, { row: 1, col: 0, value: '1 < 2' }, { row: 2, col: 1, value: true }], comment: 'two\nlines', user: 'Ann' })
    cmd.addScenario(wb, id, { name: 'Free', cells: [{ row: 0, col: 0, value: -1.5 }], locked: false, hidden: true })
    wb.setSheetProp(id, 'protection', { enabled: true })
    wb.transact('filter', () => wb.setSheetProp(id, 'autoFilter', { range: R('H1:J2'), columns: {} }))
    wb.setNames([{ name: 'solver_num', formula: '0', scopeSheetId: id, hidden: true }, { name: 'Shown', formula: 'Sheet1!$A$1' }])
    const bytes = await write(wb), xml = await part(bytes, 'xl/worksheets/sheet1.xml')
    expect(xml).toMatch(/<sheetProtection[^>]*\/><scenarios current="0" show="0"><scenario name="Best &amp; &quot;worst&quot;" locked="1" count="3" user="Ann" comment="two&#10;lines"><inputCells r="A1" val="150"\/>/)
    expect(xml.indexOf('</scenarios>')).toBeLessThan(xml.indexOf('<autoFilter'))
    expect(await part(bytes, 'xl/workbook.xml')).toContain('<definedName name="solver_num" localSheetId="0" hidden="1">0</definedName>')
    const back = await read(bytes)
    expect(back.sheets[0].props.scenarios).toEqual(wb.sheets[0].props.scenarios)
    expect(back.names.find((n) => n.name === 'solver_num')).toMatchObject({ formula: '0', hidden: true, scopeSheetId: back.sheets[0].id })
    expect(back.names.find((n) => n.name === 'Shown')!.hidden).toBeUndefined()
    // a second round, now through the preserving writer, says the same once
    const again = await part(await lean(back), 'xl/worksheets/sheet1.xml')
    expect(again.match(/<scenarios /g)).toHaveLength(1)
    expect((await part(await lean(back), 'xl/workbook.xml')).match(/hidden="1"/g)).toHaveLength(1)
  })
})

describe('Solver models in files', { timeout: 60_000 }, () => {
  each('keeps them as the hidden names Excel has', async (read, write) => {
    const wb = new Workbook()
    createEngine(wb)
    const id = wb.sheets[0].id
    cmd.setRangeInputs(wb, id, A('A1'), [[1], [2], ['=A1*3+A2'], ['=A1+A2']])
    const e = cmd.emptyModel()
    const model: cmd.SolverModel = {
      ...e, objective: '$A$3', sense: 'max', changing: '$A$1:$A$2',
      constraints: [{ lhs: '$A$4', kind: 1, rhs: '10' }, { lhs: '$A$1', kind: 4 }, { lhs: '$A$2', kind: 5 }, { lhs: '$A$1:$A$2', kind: 1, rhs: '$A$4' }], options: { ...e.options, engine: 'lp', maxTime: 60 }
    }
    cmd.setSolverModel(wb, id, model)
    const bytes = await write(wb)
    const xml = await part(bytes, 'xl/workbook.xml')
    expect(xml).toContain('<definedName name="solver_opt" localSheetId="0" hidden="1">Sheet1!$A$3</definedName>')
    expect(xml).toContain('<definedName name="solver_rhs2" localSheetId="0" hidden="1">&quot;integer&quot;</definedName>')
    const back = await read(bytes)
    createEngine(back)
    expect(cmd.solverModel(back, back.sheets[0].id)).toEqual(model)
    expect(cmd.solveNow(back, back.sheets[0].id, model).objective!.after).toBe(30)
  })
})
