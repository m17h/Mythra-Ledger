import JSZip from 'jszip'
import { beforeEach, describe, expect, it } from 'vitest'
import * as cmd from '../../commands'
import { shiftCells } from '../../commands/shiftCells'
import { book } from '../../engine/testutil'
import { createEngine } from '../../engine'
import { parseRange } from '../../model/address'
import type { Workbook } from '../../model/workbook'
import type { PivotDef } from '../../pivot/types'
import { importXlsxFast } from '../fastImport'
import { saveLosses } from '../preserve'
import { exportXlsx, importXlsx } from '../xlsx'

const day = (y: number, m: number, d: number) => Math.round(Date.UTC(y, m - 1, d) / 86400000) + 25569
const readers: [string, (b: Uint8Array) => Promise<Workbook>][] = [['fast', (b) => importXlsxFast(b)], ['classic', (b) => importXlsx(b)]]

let wb: Workbook
let sid: string

beforeEach(() => {
  const cells: Record<string, string | number> = { A1: 'Region', B1: 'Product', C1: 'Date', D1: 'Qty', E1: 'Sales' }
  const rows: [string, string, number, number, number][] = [
    ['East', 'Apple', day(2023, 1, 5), 1, 10], ['West', 'Apple', day(2023, 2, 7), 2, 20], ['East', 'Pear', day(2023, 5, 1), 3, 5], ['West', 'Pear', day(2023, 11, 2), 4, 15],
    ['East', 'Fig', day(2024, 1, 9), 5, 7], ['West', 'Fig', day(2024, 2, 9), 6, 9], ['East', 'Apple', day(2024, 7, 9), 7, 30], ['West', 'Pear', day(2024, 8, 9), 12, 4]
  ]
  rows.forEach((r, i) => r.forEach((v, c) => { cells[`${'ABCDE'[c]}${i + 2}`] = v }))
  wb = book(cells).wb
  sid = wb.sheets[0].id
  cmd.formatRange(wb, sid, parseRange('C2:C9')!, { numberFormat: 'm/d/yyyy' })
})

const sum = { field: 'Sales', agg: 'sum' as const }
const make = (more: Partial<cmd.CreatePivotInput> = {}, edits: cmd.PivotEdit[] = []) => {
  const p = cmd.createPivot(wb, { source: { sheetId: sid, range: parseRange('A1:E9')! }, newSheet: true, style: 'PivotStyleLight16', rows: [{ field: 'Region' }], values: [sum], ...more })
  return edits.length ? cmd.editPivot(wb, p.sheetId, p.pivot.id, edits) : p.pivot
}
const pivots = (w: Workbook) => cmd.allPivots(w)
const report = (w: Workbook, p: { sheetId: string; pivot: PivotDef }) => {
  const s = w.getSheet(p.sheetId)!
  const { start, end } = p.pivot.output!
  return Array.from({ length: end.row - start.row + 1 }, (_, r) => Array.from({ length: end.col - start.col + 1 }, (_, c) => s.getValue(start.row + r, start.col + c)))
}
/** What of a definition a file has to bring back. */
const shape = ({ pivot: p }: { pivot: PivotDef }) => ({
  name: p.name, rows: p.rows, cols: p.cols, values: p.values, filters: p.filters, groups: p.groups, calcFields: p.calcFields, calcItems: p.calcItems, style: p.style, layout: p.layout ?? 'compact',
  options: p.options, location: p.location, output: p.output
})
const parts = async (bytes: Uint8Array, name: RegExp): Promise<Record<string, string>> => {
  const zip = await JSZip.loadAsync(bytes)
  return Object.fromEntries(await Promise.all(Object.keys(zip.files).filter((n) => name.test(n)).sort().map(async (n) => [n, await zip.file(n)!.async('string')])))
}
/** Change parts of a file as another program would. */
const patch = async (bytes: Uint8Array, name: RegExp, change: (xml: string) => string): Promise<Uint8Array> => {
  const zip = await JSZip.loadAsync(bytes)
  for (const n of Object.keys(zip.files)) if (name.test(n)) zip.file(n, change(await zip.file(n)!.async('string')))
  return zip.generateAsync({ type: 'uint8array' })
}
/** The file without the app's own metadata: what the PivotTable parts alone say, as in a file of Excel. */
const foreign = (bytes: Uint8Array) => patch(bytes, /^xl\/workbook\.xml$/, (x) => { const out = x.replace(/<sheet [^>]*_Cellar_Metadata[^>]*\/>/, ''); expect(out).not.toBe(x); return out })
const PIVOT_PARTS = /^xl\/pivot(Tables|Cache)\/[^/]+\.xml$/

const samples: [string, () => void][] = [
  ['a plain report', () => make({ cols: [{ field: 'Product' }], filters: [{ field: 'Qty', selected: ['1', '2', '3', '7', '12'] }] })],
  ['grouped dates, partly collapsed', () => make({ rows: [{ field: 'Date' }, { field: 'Region' }] }, [{ op: 'group', field: 'Date', units: ['months', 'quarters', 'years'] }, { op: 'expand', field: 'Years (Date)', item: '2023', open: false }])],
  ['number groups and several values on rows', () => make({ rows: [{ field: 'Qty' }], cols: [{ field: 'Region' }], values: [sum, { field: 'Sales', agg: 'average', name: 'Mean', numberFormat: '0.00' }] }, [{ op: 'group', field: 'Qty', step: 5, start: 0, end: 15 }, { op: 'set', patch: { valuesOn: 'rows' } }])],
  ['manual groups', () => make({ rows: [{ field: 'Product' }] }, [{ op: 'groupItems', field: 'Product', items: ['Apple', 'Fig'], name: 'Sweet' }])],
  ['calculated fields and items', () => make({ rows: [{ field: 'Product' }], values: [sum, { field: 'Each', agg: 'sum', name: 'Price' }] }, [{ op: 'calcField', name: 'Each', formula: 'Sales/Qty' }])],
  ['a calculated item', () => make({ rows: [{ field: 'Product' }] }, [{ op: 'calcItem', field: 'Product', name: 'Both', formula: 'Apple+Fig' }])],
  ['tabular form with options and filters', () => make({ rows: [{ field: 'Region' }, { field: 'Product', repeatLabels: true }], layout: 'tabular' }, [
    { op: 'set', patch: { options: { emptyText: '-', errorText: 'n/a', showButtons: false, grandTotalCaption: 'All' }, styleOptions: { rowStripes: true }, rowGrandTotals: false, style: 'PivotStyleMedium9' } },
    { op: 'field', field: 'Product', patch: { valueFilter: { op: 'top', by: 0, value: 2, unit: 'items' }, sort: 'desc' } }, { op: 'field', field: 'Region', patch: { blankRow: true, subtotalFns: ['sum', 'count'] } }
  ])],
  ['outline form with a label filter and names', () => make({ rows: [{ field: 'Region', name: 'Area' }, { field: 'Product', labelFilter: { op: 'notEquals', value: 'Fig' } }], layout: 'outline' }, [{ op: 'renameItem', field: 'Region', item: 'East', text: 'Orient' }, { op: 'moveItem', field: 'Region', item: 'West', to: 'first' }])],
  ['shown as', () => make({ rows: [{ field: 'Date' }], cols: [{ field: 'Region' }], values: [sum, { field: 'Sales', agg: 'sum', name: 'Run', showAs: 'runningTotal', baseField: 'Years (Date)' }, { field: 'Sales', agg: 'sum', name: 'Diff', showAs: 'difference', baseField: 'Region', baseItem: { item: 'East' } }] }, [{ op: 'group', field: 'Date', units: ['years'] }])]
]

describe('PivotTables in files', () => {
  // (the classic import checks itself against the fast one, see fast/diffSetup.ts)
  it.each(samples)('writes %s so that its own parts bring it back live', async (_name, build) => {
    build()
    const made = pivots(wb)[0]
    const bytes = await exportXlsx(wb)
    for (const file of [bytes, await foreign(bytes)]) {
      const back = await importXlsx(file)
      createEngine(back)
      const p = pivots(back)[0]
      expect(p.pivot.readOnly).toBeUndefined()
      expect(shape(p)).toEqual(shape(made))
      const before = report(back, p)
      expect(before).toEqual(report(wb, made))
      cmd.refreshPivot(back, p.sheetId, p.pivot.id)
      expect(report(back, pivots(back)[0])).toEqual(before)
    }
  })

})

describe.each(readers)('PivotTables in files (%s import)', (_n, read) => {
  it('knows the total row from the total column', async () => {
    make({ cols: [{ field: 'Product' }] }, [{ op: 'set', patch: { rowGrandTotals: false } }])
    const bytes = await foreign(await exportXlsx(wb))
    // Checked with Excel: the bottom row is rowGrandTotals, whatever its menu calls it.
    expect(Object.values(await parts(bytes, /pivotTable1\.xml$/))[0]).toMatch(/ rowGrandTotals="0"(?!.* colGrandTotals)/)
    expect(pivots(await read(bytes))[0].pivot).toMatchObject({ rowGrandTotals: false })
  })

  it('writes an untouched PivotTable back as the file had it, a changed one anew', async () => {
    make({ cols: [{ field: 'Product' }] })
    const file = await foreign(await patch(await exportXlsx(wb), /pivotTable1\.xml$/, (x) => x.replace('<pivotTableDefinition ', '<pivotTableDefinition vacatedStyle="kept" ')))
    const back = await read(file)
    createEngine(back)
    expect(await parts(await exportXlsx(back), PIVOT_PARTS)).toEqual(await parts(file, PIVOT_PARTS))
    const p = pivots(back)[0]
    cmd.editPivot(back, p.sheetId, p.pivot.id, [{ op: 'set', patch: { cols: [] } }])
    const again = await exportXlsx(back)
    const xml = (await parts(again, /pivotTable1\.xml$/))['xl/pivotTables/pivotTable1.xml']
    // The attribute the app does not know survives the change.
    expect(xml).toContain('vacatedStyle="kept"')
    expect(xml).toContain('ref="A3:B6"')
    back.undo()
    expect(await parts(await exportXlsx(back), PIVOT_PARTS)).toEqual(await parts(file, PIVOT_PARTS))
  })

  it('takes the PivotTable from the file when another program changed it', async () => {
    make()
    const bytes = await patch(await exportXlsx(wb), /pivotTable1\.xml$/, (x) => x.replace('name="PivotTable1"', 'name="Changed"'))
    expect(pivots(await read(bytes)).map((p) => p.pivot.name)).toEqual(['Changed'])
  })

  it('shares one cache between reports of the same data', async () => {
    const a = make({ rows: [{ field: 'Date' }] })
    const at = pivots(wb)[0]
    cmd.createPivot(wb, { source: at.pivot.source, newSheet: true, style: '', rows: [{ field: 'Region' }], values: [sum], more: { cache: a.cache } })
    cmd.editPivot(wb, at.sheetId, at.pivot.id, [{ op: 'group', field: 'Date', units: ['years'] }])
    const bytes = await exportXlsx(wb)
    const caches = Object.keys(await parts(bytes, /pivotCacheDefinition\d+\.xml$/))
    const back = await read(await foreign(bytes))
    const list = pivots(back)
    expect(list).toHaveLength(2)
    expect(caches).toHaveLength(new Set(list.map((p) => p.pivot.cache)).size)
    if (caches.length === 1) expect(list.every((p) => p.pivot.groups?.length === 1)).toBe(true)
  })

  it('follows a table by name, also after both were renamed', async () => {
    const id = cmd.createTable(wb, sid, parseRange('A1:E9')!)
    make({ source: { sheetId: sid, range: parseRange('A1:E9')!, table: id } })
    cmd.renameTable(wb, id, 'Orders')
    cmd.renameSheet(wb, sid, 'Raw data')
    const bytes = await exportXlsx(wb)
    expect(Object.values(await parts(bytes, /pivotCacheDefinition1\.xml$/))[0]).toContain('<worksheetSource name="Orders"')
    const back = await read(await foreign(bytes))
    createEngine(back)
    const p = pivots(back)[0]
    expect(p.pivot.source.table).toBe(back.sheets.flatMap((s) => s.props.tables)[0].id)
    expect(cmd.resolvePivotSource(back, p.pivot.source).broken).toBeFalsy()
  })

  it('shows a PivotTable of an outside source without touching it', async () => {
    make()
    const file = await foreign(await patch(await exportXlsx(wb), /pivotCacheDefinition1\.xml$/, (x) => x.replace(/<cacheSource.*?<\/cacheSource>/s, '<cacheSource type="external" connectionId="1"/>')))
    const back = await read(file)
    createEngine(back)
    const p = pivots(back)[0]
    expect(p.pivot.readOnly).toBeTruthy()
    expect(report(back, p)).toEqual(report(wb, pivots(wb)[0]))
    expect(() => cmd.editPivot(back, p.sheetId, p.pivot.id, [{ op: 'clearFilters' }])).toThrow(p.pivot.readOnly)
    expect(await parts(await exportXlsx(back), PIVOT_PARTS)).toEqual(await parts(file, PIVOT_PARTS))
  })
})

describe('PivotTables and changes of the sheets around them', () => {
  it('keeps source and place right in the file', async () => {
    make({ newSheet: false, sheetId: sid, location: { row: 2, col: 7 } })
    cmd.insertRows(wb, sid, 0, 2)
    cmd.insertCols(wb, sid, 0, 1)
    cmd.renameSheet(wb, sid, 'It’s new')
    const bytes = await exportXlsx(wb)
    const [cache] = Object.values(await parts(bytes, /pivotCacheDefinition1\.xml$/))
    expect(cache).toContain('<worksheetSource ref="B3:F11" sheet="It’s new"')
    const back = await importXlsxFast(await foreign(bytes))
    createEngine(back)
    const p = pivots(back)[0]
    expect(p.pivot.location).toEqual({ row: 4, col: 8 })
    cmd.setCellInput(back, p.sheetId, 3, 5, '1000')
    cmd.refreshPivot(back, p.sheetId, p.pivot.id)
    expect(report(back, pivots(back)[0]).at(-1)).toEqual(['Grand Total', 1090])
    back.undo()
    expect(report(back, pivots(back)[0]).at(-1)).toEqual(['Grand Total', 100])
  })

  it('leaves out the PivotTable when its report was deleted, and brings it back with undo', async () => {
    const at = make() && pivots(wb)[0]
    cmd.deletePivot(wb, at.sheetId, at.pivot.id)
    expect(await parts(await exportXlsx(wb), PIVOT_PARTS)).toEqual({})
    wb.undo()
    expect(Object.keys(await parts(await exportXlsx(wb), PIVOT_PARTS))).toHaveLength(3)
  })

  it('writes both reports of a duplicated sheet', async () => {
    make()
    const at = pivots(wb)[0]
    cmd.duplicateSheet(wb, at.sheetId)
    const back = await importXlsxFast(await foreign(await exportXlsx(wb)))
    expect(pivots(back)).toHaveLength(2)
    expect(new Set(pivots(back).map((p) => p.pivot.name)).size).toBe(2)
  })
})

describe('a PivotTable whose source changed since its last refresh', () => {
  const definition = (p: Record<string, string>) => p[Object.keys(p).find((n) => /CacheDefinition/.test(n))!]
  const records = (p: Record<string, string>) => p[Object.keys(p).find((n) => /CacheRecords/.test(n))!]
  /** Saved without a warning, and what a program that knows only the file reads. */
  const saved = async (w = wb) => {
    expect(await saveLosses(w)).toEqual([])
    const bytes = await exportXlsx(w)
    return { parts: await parts(bytes, PIVOT_PARTS), next: await importXlsxFast(await foreign(bytes)), bytes }
  }
  const cases: [string, (p: PivotDef) => void, (def: string) => void][] = [
    ['a renamed column and inserted ones', () => { cmd.setCellInput(wb, sid, 0, 4, 'Revenue'); cmd.insertCols(wb, sid, 1, 2); cmd.setCellInput(wb, sid, 0, 1, 'New 1'); cmd.setCellInput(wb, sid, 0, 2, 'New 2'); cmd.insertCols(wb, sid, 6, 1); cmd.setCellInput(wb, sid, 0, 6, 'More') },
      (d) => { expect(d).toContain('ref="A1:H9"'); expect([...d.matchAll(/<cacheField name="([^"]*)"/g)].map((m) => m[1])).toEqual(['Region', 'New 1', 'New 2', 'Product', 'Date', 'Qty', 'More', 'Sales']) }],
    ['a header that is empty now', () => cmd.setCellInput(wb, sid, 0, 4, ''), (d) => expect(d).toContain('name="Sales"')],
    ['a deleted column', () => cmd.deleteCols(wb, sid, 4, 1), (d) => expect(d).toContain('ref="A1:D9"')],
    ['deleted cells of a column', () => shiftCells(wb, sid, { axis: 'col', at: 4, count: 1, from: 0, to: 8, insert: false }), (d) => expect(d).toContain('name="Sales"')],
    ['a deleted header row', () => cmd.deleteRows(wb, sid, 0, 1), (d) => expect(d).toContain('name="Sales"')],
    ['all of it deleted', () => cmd.deleteCols(wb, sid, 0, 5), (d) => expect(d).toContain('ref="A1:E9" sheet="Sheet1"')],
    ['a deleted sheet', () => cmd.deleteSheet(wb, sid), (d) => expect(d).toContain('ref="A1:E9" sheet="Sheet1"')]
  ]
  for (const [name, change, check] of cases) it(`stays one: ${name}`, async () => {
    const p = make({ cols: [{ field: 'Product' }] }), place = pivots(wb)[0]
    change(p)
    const { parts: files, next, bytes } = await saved()
    check(definition(files))
    expect(definition(files)).not.toContain('refreshOnLoad')
    expect(records(files).match(/<r>/g)).toHaveLength(8)
    expect(shape(pivots(next)[0])).toEqual(shape({ pivot: pivots(wb)[0].pivot }))
    expect(report(next, pivots(next)[0])).toEqual(report(wb, place))
    // Opened again and changed there: the copy of the data in the file is as good.
    const again = await importXlsx(bytes), q = pivots(again)[0]
    again.transact('Mark as changed', () => again.setSheetProp(q.sheetId, 'pivots', [{ ...q.pivot, name: 'Other', native: { ...q.pivot.native!, edited: true } }]))
    const third = await saved(again)
    expect(records(third.parts).match(/<r>/g)).toHaveLength(8)
    expect(report(third.next, pivots(third.next)[0])).toEqual(report(wb, place))
    for (let i = 0; i < 8 && wb.canUndo; i++) wb.undo()
  })

  it('stays one when its table became a range or its name was deleted', async () => {
    const id = cmd.createTable(wb, sid, parseRange('A1:E9')!, { name: 'Data1' })
    wb.transact('n', () => wb.setNames([...wb.names, { name: 'Zone', formula: '=Sheet1!$A$1:$E$9' }]))
    make({ source: { sheetId: sid, range: parseRange('A1:E9')!, table: id } })
    make({ source: { sheetId: sid, range: parseRange('A1:E9')!, name: 'Zone' } })
    cmd.convertTableToRange(wb, id)
    wb.transact('n', () => wb.setNames([]))
    const { parts: files } = await saved()
    expect(Object.values(files).join()).toContain('<worksheetSource name="Data1"/>')
    expect(Object.values(files).join()).toContain('<worksheetSource name="Zone"/>')
  })

  it('warns when nothing knows its data any more', async () => {
    make()
    cmd.deleteCols(wb, sid, 4, 1)
    wb.pivotData.clear()
    expect((await saveLosses(wb)).map((l) => l.message)).toEqual([expect.stringContaining('PivotTables whose source data is gone')])
  })
})
