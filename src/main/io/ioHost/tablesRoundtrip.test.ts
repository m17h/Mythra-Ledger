/**
 * Tables, table filters and outlines as native OOXML: both export paths (classic, lean package) read
 * back by both import paths (classic, fast), with our metadata sheet disabled as if Excel had saved it.
 */
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { mkdtemp, readFile, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import JSZip from 'jszip'
import * as cmd from '../../../core/commands'
import { applyAutoFilter } from '../../../core/commands/filter'
import { createEngine } from '../../../core/engine'
import { parseAddress, parseRange } from '../../../core/model/address'
import { tableAutoFilter } from '../../../core/model/tables'
import { Workbook } from '../../../core/model/workbook'
import { importXlsxFast } from '../../../core/io/fastImport'
import { exportXlsx, importXlsx } from '../../../core/io/xlsx'
import { SaveMirror } from '../../../core/io/save/mirror'
import { beginHostSave } from '../../../core/io/save/prepare'
import { HostState, runHostSave } from './hostCore'

const R = (a: string) => parseRange(a)!
let dir = ''
beforeEach(async () => { dir = await mkdtemp(join(tmpdir(), 'cellar-tables-')) })
afterEach(async () => { await rm(dir, { recursive: true, force: true }) })

async function leanFile(wb: Workbook): Promise<Uint8Array> {
  const path = join(dir, `t-${Math.random().toString(36).slice(2)}.xlsx`)
  const job = beginHostSave(wb, new SaveMirror(wb), { yieldFn: async () => {} })
  await runHostSave({ ...(await job.request()), path }, new HostState())
  job.commit()
  return new Uint8Array(await readFile(path))
}

async function parts(bytes: Uint8Array): Promise<Map<string, string>> {
  const zip = await JSZip.loadAsync(bytes)
  const out = new Map<string, string>()
  for (const n of Object.keys(zip.files)) if (/\.xml$/.test(n)) out.set(n, await zip.file(n)!.async('string'))
  return out
}

async function edited(bytes: Uint8Array, change: (name: string, xml: string) => string): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(bytes)
  for (const n of Object.keys(zip.files)) if (/\.xml$/.test(n)) zip.file(n, change(n, await zip.file(n)!.async('string')))
  return zip.generateAsync({ type: 'uint8array' })
}
const withoutSidecar = (b: Uint8Array) => edited(b, (_, xml) => xml.replace('Cellar metadata v1', 'not a sidecar'))

const EXPORTS = [['classic export', exportXlsx], ['lean export', leanFile]] as const
const IMPORTS = [['classic import', importXlsx], ['fast import', importXlsxFast]] as const

function sample(): Workbook {
  const wb = new Workbook()
  wb.engine = createEngine(wb)
  const s = wb.sheets[0]
  cmd.setRangeInputs(wb, s.id, { row: 1, col: 1 }, [['Item', 'Qty', "Unit price [€] 'net'", 'Line\nbreak'], ['a*', 1, 10, 'x'], ['bee', 2, 20, 'y'], [null, 3, 30, 'z'], ['axe', 4, 40, 'x']])
  const id = cmd.createTable(wb, s.id, R('B2:E6'), { name: 'Sales', styleName: 'TableStyleDark3' })
  cmd.setCellInput(wb, s.id, 2, 5, '=[@Qty]*2')
  cmd.autoExpandTables(wb, s.id, R('F3:F3'))
  cmd.setTableOptions(wb, id, { totalsRow: true, showFirstColumn: true, showBandedColumns: true, showBandedRows: false })
  cmd.setTotalsFunction(wb, id, 'Qty', 'stdDev')
  cmd.setTotalsFunction(wb, id, 3, 'custom', '=COUNTA([Line\nbreak])')
  applyAutoFilter(wb, s.id, { ...tableAutoFilter(s.props.tables[0]), columns: { 1: { custom: [{ operator: 'or:beginsWith', value: 'a' }, { operator: 'or:contains', value: 'e*' }] }, 2: { top10: { top: true, percent: false, value: 3 } } }, sort: [{ col: 2, descending: true }] }, 'Filter', id)
  // a second table without header buttons, and one without a header row or style
  cmd.setRangeInputs(wb, s.id, { row: 1, col: 8 }, [['p', 'q'], [1, 2], [3, 4]])
  cmd.setTableOptions(wb, cmd.createTable(wb, s.id, R('I2:J4')), { filterButton: false })
  cmd.setRangeInputs(wb, s.id, { row: 1, col: 12 }, [['m'], [1], [2]])
  cmd.setTableOptions(wb, cmd.createTable(wb, s.id, R('M2:M4')), { headerRow: false, styleName: null })
  cmd.setCellInput(wb, s.id, 0, 0, '=SUM(Sales[Qty])')
  // outlines and a sheet filter on a second sheet
  const o = cmd.addSheet(wb, 'Outline')
  cmd.setRangeInputs(wb, o.id, { row: 0, col: 0 }, [['k', 'v'], ['a', 1], ['', 2], ['a', 3], ['b', 4], ['c', 5]])
  applyAutoFilter(wb, o.id, { range: R('A1:B6'), columns: { 0: { values: ['a', ''] }, 1: { custom: [{ operator: 'greaterThan', value: '0' }, { operator: 'lessThan', value: '9' }] } } })
  cmd.groupLines(wb, o.id, 'row', 9, 20); cmd.groupLines(wb, o.id, 'row', 12, 14); cmd.groupLines(wb, o.id, 'row', 16, 17)
  cmd.setGroupCollapsed(wb, o.id, 'row', { start: 12, end: 14, level: 2 }, true)
  cmd.groupLines(wb, o.id, 'col', 3, 5)
  cmd.setGroupCollapsed(wb, o.id, 'col', { start: 3, end: 5, level: 1 }, true)
  const above = cmd.addSheet(wb, 'Above')
  cmd.setOutlineSettings(wb, above.id, { summaryAbove: true, summaryLeft: true })
  cmd.groupLines(wb, above.id, 'row', 4, 6)
  cmd.setGroupCollapsed(wb, above.id, 'row', { start: 4, end: 6, level: 1 }, true)
  cmd.groupLines(wb, above.id, 'col', 2, 3)
  return wb
}

const plain = (v: unknown) => JSON.parse(JSON.stringify(v, (k, x) => (k === 'id' ? undefined : x)))
const view = (wb: Workbook) => wb.sheets.slice(0, 3).map((s) => ({
  tables: plain(s.props.tables), autoFilter: s.props.autoFilter && plain(s.props.autoFilter), rowGroups: plain(s.props.rowGroups), colGroups: plain(s.props.colGroups),
  above: !!s.props.summaryAbove, left: !!s.props.summaryLeft, hiddenRows: [...s.hiddenRows].sort((a, b) => a - b), hiddenCols: [...s.hiddenCols].sort((a, b) => a - b),
  cells: [...s.cells].filter(([, c]) => c.value !== null || c.formula !== undefined).sort((a, b) => a[0] - b[0]).map(([k, c]) => [k, c.value, c.formula])
}))

describe('native round trip', { timeout: 60_000 }, () => {
  for (const [en, exp] of EXPORTS) for (const [inn, imp] of IMPORTS) {
    it(`${en}, ${inn}: with and without the metadata sheet`, async () => {
      const wb = sample()
      const want = view(wb)
      expect(want[0].hiddenRows).toEqual([2, 3, 4]) // lowest Qty; no literal "e*"; blank
      const bytes = await exp(wb)
      expect(view(await imp(bytes))).toEqual(want)
      expect(view(await imp(await withoutSidecar(bytes)))).toEqual(want)
    })
  }
  it('writes what Excel expects', async () => {
    for (const [, exp] of EXPORTS) {
      const p = await parts(await exp(sample()))
      const t = p.get('xl/tables/table1.xml')!
      expect(t).toContain('ref="B2:F7" headerRowCount="1" totalsRowCount="1"')
      expect(t).toContain('<autoFilter ref="B2:F6"><filterColumn colId="0"><customFilters><customFilter val="a*"/><customFilter val="*e~**"/></customFilters></filterColumn><filterColumn colId="1"><top10 top="1" percent="0" val="3"/></filterColumn></autoFilter><sortState ref="B3:F6"><sortCondition descending="1" ref="C3:C6"/></sortState>')
      expect(t).toContain('<calculatedColumnFormula>Sales[[#This Row],[Qty]]*2</calculatedColumnFormula>')
      expect(t).toContain('totalsRowLabel="Total"')
      expect(t).toContain('totalsRowFunction="stdDev"')
      expect(t).toContain('name="Line_x000a_break" totalsRowFunction="custom"')
      expect(p.get('xl/tables/table2.xml')).not.toContain('<autoFilter')
      const s1 = p.get('xl/worksheets/sheet1.xml')!
      expect(s1).toContain('Sales[[#This Row],[Qty]]*2')
      expect(s1).toContain('SUBTOTAL(107,Sales[Qty])')
      const s2 = p.get('xl/worksheets/sheet2.xml')!
      expect(s2).toContain('<filters blank="1"><filter val="a"/></filters>')
      expect(s2).toContain('<customFilters and="1">')
      expect(s2).toMatch(/<sheetFormatPr[^>]*outlineLevelRow="2"/)
      const rows = [...s2.matchAll(/<row\b[^>]*>/g)].map((m) => m[0])
      // the mark is on the summary row, not on the detail rows
      expect(rows.filter((r) => / collapsed="1"/.test(r)).map((r) => / r="(\d+)"/.exec(r)![1])).toEqual(['16'])
      expect(rows.find((r) => / r="13"/.test(r))).toMatch(/hidden="1".*outlineLevel="2"/)
      expect(s2).toMatch(/<col min="7" max="7"[^>]*collapsed="1"\/>/)
      expect(p.get('xl/worksheets/sheet3.xml')).toContain('<outlinePr summaryBelow="0" summaryRight="0"/>')
    }
  })
  it('reads tables as Excel writes them (defaults left out)', async () => {
    const wb = new Workbook()
    wb.engine = createEngine(wb)
    cmd.setRangeInputs(wb, wb.sheets[0].id, { row: 0, col: 0 }, [['A', 'B'], [1, 2], [3, 4]])
    cmd.createTable(wb, wb.sheets[0].id, R('A1:B3'))
    const xml = '<?xml version="1.0"?><table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="x" displayName="Table1" ref="A1:B3" totalsRowShown="0"><autoFilter ref="A1:B3"><filterColumn colId="1" hiddenButton="1"/></autoFilter><tableColumns count="2"><tableColumn id="1" name="A"/><tableColumn id="2" name="B" dataDxfId="0"/></tableColumns><tableStyleInfo showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/></table>'
    const bytes = await edited(await withoutSidecar(await exportXlsx(wb)), (n, x) => (n.startsWith('xl/tables/') ? xml : x))
    for (const [, imp] of IMPORTS) {
      const t = (await imp(bytes)).sheets[0].props.tables[0]
      expect(t).toMatchObject({ name: 'Table1', headerRow: true, totalsRow: false, styleName: '', showBandedRows: true })
      expect(t.filter).toBeUndefined()
      expect(t.filterButton).toBeUndefined()
      expect(parseAddress('A1')).toEqual(t.range.start)
    }
  })
})
