/**
 * Every kind of filter criterion and sort, ignored errors and iterative settings as native OOXML: both
 * export paths read back by both import paths, without our metadata sheet, plus XML as Excel writes it.
 */
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { mkdtemp, readFile, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import JSZip from 'jszip'
import * as cmd from '../../../core/commands'
import { applyAutoFilter, DYNAMIC_TYPES } from '../../../core/commands/filter'
import { createEngine } from '../../../core/engine'
import { parseRange } from '../../../core/model/address'
import { tableAutoFilter } from '../../../core/model/tables'
import type { AutoFilter, SortKey } from '../../../core/model/types'
import { Workbook } from '../../../core/model/workbook'
import { importXlsxFast } from '../../../core/io/fastImport'
import { autoFilterFrom, dxfColors, sortStateFrom } from '../../../core/io/tableXml'
import { exportXlsx, importXlsx } from '../../../core/io/xlsx'
import { SaveMirror } from '../../../core/io/save/mirror'
import { beginHostSave } from '../../../core/io/save/prepare'
import { HostState, runHostSave } from './hostCore'

const R = (a: string) => parseRange(a)!
let dir = ''
beforeEach(async () => { dir = await mkdtemp(join(tmpdir(), 'cellar-filters-')) })
afterEach(async () => { await rm(dir, { recursive: true, force: true }) })

async function leanFile(wb: Workbook): Promise<Uint8Array> {
  const path = join(dir, `t-${Math.random().toString(36).slice(2)}.xlsx`)
  const job = beginHostSave(wb, new SaveMirror(wb), { yieldFn: async () => {} })
  await runHostSave({ ...(await job.request()), path }, new HostState())
  job.commit()
  return new Uint8Array(await readFile(path))
}
async function withoutSidecar(bytes: Uint8Array): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(bytes)
  for (const n of Object.keys(zip.files)) if (/\.xml$/.test(n)) zip.file(n, (await zip.file(n)!.async('string')).replace('Cellar metadata v1', 'not a sidecar'))
  return zip.generateAsync({ type: 'uint8array' })
}

const COLUMNS: AutoFilter['columns'][] = [
  { 0: { color: { by: 'cell', color: '#FF0000' } }, 1: { color: { by: 'font', color: '#00B050' } } },
  { 0: { color: { by: 'cell' } }, 1: { color: { by: 'font' } } },
  { 1: { icon: { set: '3Arrows', id: 2 } }, 2: { icon: { set: '3Arrows' } } },
  { 1: { icon: { set: '3Stars', id: 1 } } },
  { 2: { dateGroups: [{ year: 2025 }, { year: 2024, month: 2 }, { year: 2024, month: 3, day: 9 }], values: ['x', ''] }, 1: { dynamic: { type: 'M3' } } },
  { 1: { dynamic: { type: 'Q2' } } }
]
const SORT: SortKey[] = [
  { col: 0, descending: false, by: 'cellColor', color: '#FF0000' }, { col: 1, descending: true, by: 'fontColor', color: '#00B050' }, { col: 0, descending: false, by: 'cellColor' },
  { col: 1, descending: false, by: 'icon', icon: { set: '3Arrows', id: 1 } }, { col: 2, descending: false, customList: 'High,Low' },
  { col: 2, descending: true, by: 'icon', icon: { set: '3Stars', id: 2 } }, { col: 1, descending: false, by: 'icon', icon: { set: '5Boxes' } }, { col: 0, descending: false, by: 'cellColor', color: 'theme:accent1' }
]

function sample(): Workbook {
  const wb = new Workbook()
  wb.engine = createEngine(wb)
  COLUMNS.forEach((columns, i) => {
    const s = i ? cmd.addSheet(wb, `S${i}`) : wb.sheets[0]
    cmd.setRangeInputs(wb, s.id, { row: 0, col: 0 }, [['a', 'b', 'c'], [1, 2, 3], [4, 5, 6], [7, 8, 9]])
    cmd.formatRange(wb, s.id, R('A2'), { fill: { color: '#FF0000' } })
    if (i % 2) applyAutoFilter(wb, s.id, { range: R('A1:C4'), columns, sort: SORT, sortCaseSensitive: true })
    else {
      const id = cmd.createTable(wb, s.id, R('A1:C4'))
      applyAutoFilter(wb, s.id, { ...tableAutoFilter(s.props.tables[0]), columns, sort: SORT, sortCaseSensitive: true }, 'Filter', id)
    }
  })
  const s = cmd.addSheet(wb, 'Plain')
  cmd.setRangeInputs(wb, s.id, { row: 0, col: 0 }, [['c', 'a', 'b'], [1, 2, 3]])
  wb.setSheetProp(s.id, 'sortState', { range: R('A1:C2'), keys: [{ col: 0, descending: true }], leftToRight: true, caseSensitive: true })
  const bare = cmd.createTable(wb, s.id, R('E1:F4'))
  cmd.setTableOptions(wb, bare, { headerRow: false })
  cmd.sortList(wb, s.id, { range: R('E2:F4'), keys: [{ col: 5, descending: true }], header: false, tableId: bare })
  wb.setSheetProp(s.id, 'ignoredErrors', [{ ranges: [R('A1'), R('C1:D9')], checks: ['evalError', 'numberStoredAsText'] }, { ranges: [R('B2')], checks: ['formulaRange'] }])
  cmd.setCellInput(wb, s.id, 8, 0, '=1/0')
  wb.setWorkbookProps({ ...wb.props, iterativeCalc: { enabled: true, maxIterations: 25, maxChange: 0.01 } })
  return wb
}
const kept = (wb: Workbook) => ({
  iterative: wb.props.iterativeCalc,
  sheets: wb.sheets.map((s) => ({ name: s.name, filter: s.props.autoFilter, tables: s.props.tables.map((t) => t.filter), sort: s.props.sortState, ignored: s.props.ignoredErrors, hidden: [...s.hiddenRows] }))
})

describe('filters, sorts and ignored errors in files', () => {
  for (const [out, save] of [['classic export', exportXlsx], ['lean export', leanFile]] as const)
    for (const [back, load] of [['classic import', importXlsx], ['fast import', importXlsxFast]] as const)
      it(`${out} then ${back} keeps every criterion natively`, async () => {
        const wb = sample()
        const bytes = await save(wb)
        const plain = kept(await load(await withoutSidecar(bytes)))
        plain.sheets.pop() // the disabled metadata sheet
        expect(plain).toEqual(kept(wb))
        expect(kept(await load(bytes))).toEqual(kept(wb))
      })

  it('reads what Excel writes', () => {
    const dxfs = dxfColors('<styleSheet><dxfs count="4"><dxf><font><b val="0"/><color rgb="FFFF0000"/></font></dxf><dxf><fill><patternFill patternType="solid"><fgColor rgb="FF00B050"/><bgColor indexed="65"/></patternFill></fill></dxf><dxf><fill><patternFill patternType="solid"><fgColor auto="1"/><bgColor indexed="65"/></patternFill></fill></dxf><dxf><fill><patternFill patternType="none"><fgColor indexed="64"/><bgColor indexed="65"/></patternFill></fill></dxf></dxfs></styleSheet>', (a) => a.rgb && '#' + a.rgb.slice(2))
    const read = (body: string) => autoFilterFrom(`<worksheet><autoFilter ref="A1:D7">${body}</autoFilter></worksheet>`, dxfs)!
    expect(read('<filterColumn colId="1"><colorFilter dxfId="1"/></filterColumn><filterColumn colId="2"><colorFilter dxfId="2" cellColor="0"/></filterColumn><filterColumn colId="3"><colorFilter dxfId="3"/></filterColumn>').columns)
      .toEqual({ 1: { color: { by: 'cell', color: '#00B050' } }, 2: { color: { by: 'font' } }, 3: { color: { by: 'cell' } } })
    expect(read('<filterColumn colId="0"><extLst><ext uri="{1AD28BCE-077C-4C59-8B6E-1921CE8616D4}" xmlns:xlrd2="x"><xlrd2:filterColumn><xlrd2:filters><xlrd2:dateGroupItem year="2025" dateTimeGrouping="year"/><xlrd2:dateGroupItem year="2024" month="6" day="17" dateTimeGrouping="day"/></xlrd2:filters></xlrd2:filterColumn></ext></extLst></filterColumn><filterColumn colId="1"><filters><filter val="North"/></filters></filterColumn>').columns)
      .toEqual({ 0: { dateGroups: [{ year: 2025 }, { year: 2024, month: 6, day: 17 }] }, 1: { values: ['North'] } })
    expect(read('<filterColumn colId="3"><mc:AlternateContent xmlns:mc="m"><mc:Choice Requires="x14"><x14:iconFilter iconSet="3Stars" iconId="0"/></mc:Choice><mc:Fallback><customFilters><customFilter val=""/><customFilter operator="notEqual" val=" "/></customFilters></mc:Fallback></mc:AlternateContent></filterColumn>').columns)
      .toEqual({ 3: { icon: { set: '3Stars', id: 0 } } })
    expect(read('<filterColumn colId="0"><dynamicFilter type="thisYear" val="46023" maxVal="46388"/></filterColumn>').columns).toEqual({ 0: { dynamic: { type: 'thisYear', value: 46023, maxValue: 46388 } } })
    expect(read('<sortState caseSensitive="1" ref="A2:D7"><sortCondition sortBy="fontColor" ref="C1:C7" dxfId="0"/><sortCondition sortBy="icon" ref="D1:D7" iconSet="3Arrows" iconId="1"/><sortCondition ref="B1:B7" customList="South,North"/></sortState>'))
      .toMatchObject({ sortCaseSensitive: true, sort: [{ col: 2, by: 'fontColor', color: '#FF0000' }, { col: 3, by: 'icon', icon: { set: '3Arrows', id: 1 } }, { col: 1, customList: 'South,North' }] })
    expect(sortStateFrom('<worksheet><autoFilter ref="A1:B2"><sortState ref="A1:B2"><sortCondition ref="A1:A2"/></sortState></autoFilter><sortState columnSort="1" ref="A1:D7"><sortCondition descending="1" ref="A2:D2"/></sortState></worksheet>', dxfs))
      .toEqual({ range: R('A1:D7'), keys: [{ col: 1, descending: true }], leftToRight: true })
    expect(DYNAMIC_TYPES.size).toBe(34)
  })
})
