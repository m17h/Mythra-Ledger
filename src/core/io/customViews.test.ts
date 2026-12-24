import { readFileSync } from 'node:fs'
import { describe, expect, it } from 'vitest'
import * as cmd from '../commands'
import { applyAutoFilter } from '../commands/filter'
import { setPrintSettings } from '../commands/print'
import { createEngine } from '../engine'
import { parseRange } from '../model/address'
import type { CustomView } from '../model/types'
import { Workbook } from '../model/workbook'
import { importXlsxFast } from './fastImport'
import { Package } from './preserve/fixture'
import { exportXlsx, importXlsx } from './xlsx'

/** Made by Excel (scripts/excel/make-slicers.ps1), with three custom views. */
const FILE = new Uint8Array(readFileSync(new URL('./fixtures/windows.xlsx', import.meta.url)))
const saved = async (wb: Workbook) => { const p = await Package.open(await exportXlsx(wb)); expect(p.problems()).toEqual([]); return p }
/** Sheet ids are new with every import. */
const byName = (wb: Workbook) => (wb.props.customViews ?? []).map((v) => ({ ...v, sheetId: wb.getSheet(v.sheetId!)?.name, sheets: Object.fromEntries(Object.entries(v.sheets).flatMap(([id, s]) => (wb.getSheet(id) ? [[wb.getSheet(id)!.name, s]] : []))) }))
const view = (wb: Workbook, name: string): CustomView => wb.props.customViews!.find((v) => v.name === name)!
const parts = (p: Package) => [1, 2, 3, 4].map((i) => p.text.get(`xl/worksheets/sheet${i}.xml`)?.match(/<customSheetViews>.*<\/customSheetViews>/s)?.[0])
const names = (p: Package) => [...p.text.get('xl/workbook.xml')!.matchAll(/<definedName name="(Z_[^"]*)" localSheetId="(\d+)" hidden="1">([^<]*)</g)].map((m) => `${m[1].split('_.wvu.')[1]} ${m[2]} ${m[3]}`)
const shown = (wb: Workbook, i: number) => ({ rows: cmd.spansOf(wb.sheets[i].hiddenRows), cols: cmd.spansOf(wb.sheets[i].hiddenCols) })
const add = (wb: Workbook, name: string, o: { print?: boolean; hidden?: boolean } = {}) =>
  cmd.addCustomView(wb, { id: crypto.randomUUID().toUpperCase(), name, print: o.print ?? true, hidden: o.hidden ?? true, sheetId: wb.sheets[0].id, sheets: Object.fromEntries(wb.sheets.map((s) => [s.id, { zoom: s.props.zoom }])) })

describe('custom views in files', { timeout: 60_000 }, () => {
  it('reads what Excel wrote', async () => {
    const wb = await importXlsxFast(FILE), all = byName(wb)
    expect(all).toEqual(byName(await importXlsx(FILE)))
    expect(all.map((v) => [v.name, v.print, v.hidden, v.sheetId])).toEqual([['Only the place', false, false, 'Frozen'], ['Part of it', true, true, 'Frozen'], ['Everything', true, true, 'Split']])
    expect(all[1].sheets.Frozen).toMatchObject({
      zoom: 1, freeze: { rows: 2, cols: 1 }, hiddenRows: [[4, 8]], filter: { range: parseRange('A10:J60'), columns: { 0: { custom: [{ value: '100' }] } } },
      print: { orientation: 'landscape', printArea: parseRange('A1:F30') }
    })
    expect(all[0].sheets.Split).toEqual({ zoom: 0.8, split: { rows: 8, cols: 3, to: { row: 39, col: 8 } } })
    // Their names are not names of the user.
    expect(wb.names).toEqual([])
  })

  it('writes views nobody touched with the text of the file, and names as they were', async () => {
    const p = await saved(await importXlsxFast(FILE)), was = await Package.open(FILE)
    const plain = (x: string | undefined) => x?.replace(/ xr:uid="[^"]*"/g, '')
    expect(parts(p).map(plain)).toEqual(parts(was).map(plain))
    expect(p.text.get('xl/workbook.xml')).toContain(was.text.get('xl/workbook.xml')!.match(/<customWorkbookViews>.*<\/customWorkbookViews>/s)![0])
    expect(names(p).sort()).toEqual(names(was).sort())
  })

  it('new, replaced and deleted views', async () => {
    const wb = await importXlsxFast(FILE), sheet = wb.sheets[3]
    cmd.deleteCustomView(wb, view(wb, 'Part of it').id)
    cmd.setHidden(wb, sheet.id, 'row', 2, 3, true)
    cmd.setHidden(wb, sheet.id, 'row', 1, 1, true)
    cmd.setHidden(wb, sheet.id, 'row', 2, 2, false)
    cmd.setHidden(wb, sheet.id, 'col', 1, 1, true)
    setPrintSettings(wb, sheet.id, { orientation: 'landscape', header: '&LTop', printTitlesRows: [0, 1], rowBreaks: [20], margins: { left: 1, right: 1, top: 1, bottom: 1, header: 0.5, footer: 0.5 } })
    applyAutoFilter(wb, sheet.id, { range: parseRange('A5:C60')!, columns: { 1: { custom: [{ operator: 'lessThan', value: '30' }] } } })
    add(wb, 'everything')
    expect(byName(wb).map((v) => v.name)).toEqual(['Only the place', 'everything'])
    const p = await saved(wb), again = byName(await importXlsxFast(await exportXlsx(wb)))
    expect(again).toEqual(JSON.parse(JSON.stringify(byName(wb))))
    // Rows the filter hides are the filter's.
    expect(again[1].sheets.Down).toMatchObject({ hiddenRows: [[1, 1], [3, 3]], hiddenCols: [[1, 1]] })
    expect(names(p)).toEqual(['FilterData 1 Frozen!$A$10:$J$60', 'PrintArea 1 Frozen!$A$1:$F$30', 'Rows 1 Frozen!$5:$9', 'Cols 3 Down!$B:$B', 'FilterData 3 Down!$A$5:$C$60', 'PrintTitles 3 Down!$1:$2', 'Rows 3 Down!$2:$2,Down!$4:$4'])
    expect(p.text.get('xl/workbook.xml')).not.toContain('Part of it')
  })

  it('a new workbook with views; without them nothing is written', async () => {
    const wb = new Workbook()
    createEngine(wb)
    cmd.setRangeInputs(wb, wb.sheets[0].id, { row: 0, col: 0 }, [['1', '2']])
    cmd.setHidden(wb, wb.sheets[0].id, 'col', 1, 2, true)
    expect(parts(await Package.open(await exportXlsx(wb)))[0]).toBeUndefined()
    add(wb, 'Mine & <yours>', { print: false })
    const p = await saved(wb)
    expect(parts(p)[0]).toMatch(/^<customSheetViews><customSheetView guid="\{[0-9A-F-]{36}\}" hiddenColumns="1"><\/customSheetView><\/customSheetViews>$/)
    expect(byName(await importXlsxFast(await exportXlsx(wb)))).toEqual(byName(wb))
    cmd.deleteCustomView(wb, wb.props.customViews![0].id)
    expect(wb.props.customViews).toBeUndefined()
    expect(p.text.get('xl/workbook.xml')).toContain('Mine &amp; &lt;yours&gt;')
  })

  it('a copied sheet is in no view, a deleted one takes its part with it', async () => {
    const wb = await importXlsxFast(FILE)
    cmd.duplicateSheet(wb, wb.sheets[1].id)
    cmd.deleteSheet(wb, wb.sheets[0].id)
    const p = await saved(wb)
    expect(parts(p).map((x) => x?.match(/<customSheetView /g)?.length ?? 0)).toEqual([3, 0, 3, 3])
    expect(names(p).every((n) => n.includes(' 0 Frozen!'))).toBe(true)
  })
})

describe('custom views', { timeout: 60_000 }, () => {
  it('shows hidden rows and columns, filter, print settings and sheets of a view as one step', async () => {
    const wb = await importXlsxFast(FILE), sheet = wb.sheets[1]
    createEngine(wb)
    const before = [shown(wb, 1), sheet.props.autoFilter, sheet.props.print]
    expect(cmd.applyCustomView(wb, view(wb, 'Part of it').id)).toBe(true)
    // Every value of column A is below 100: the filter hides all of its rows.
    expect(shown(wb, 1)).toEqual({ rows: [[4, 8], [10, 59]], cols: [] })
    expect(sheet.props.print).toMatchObject({ orientation: 'landscape', printArea: parseRange('A1:F30') })
    expect(cmd.applyCustomView(wb, view(wb, 'Everything').id)).toBe(true)
    expect([shown(wb, 1), sheet.props.autoFilter, sheet.props.print?.printArea]).toEqual([{ rows: [], cols: [] }, undefined, undefined])
    wb.undo()
    expect(shown(wb, 1).rows).toEqual([[4, 8], [10, 59]])
    wb.undo()
    expect([shown(wb, 1), sheet.props.autoFilter, sheet.props.print]).toEqual(before)
    cmd.setSheetProps(wb, wb.sheets[2].id, { hidden: true })
    add(wb, 'Three sheets')
    cmd.setSheetProps(wb, wb.sheets[2].id, { hidden: false })
    cmd.applyCustomView(wb, view(wb, 'Three sheets').id)
    expect(wb.sheets.map((s) => !!s.props.hidden)).toEqual([false, false, true, false])
  })

  it('moves with inserted and deleted rows and columns, as undo does', async () => {
    const wb = await importXlsxFast(FILE), id = wb.sheets[1].id, was = JSON.stringify(wb.props.customViews)
    cmd.insertRows(wb, id, 5, 2)
    cmd.insertCols(wb, id, 0, 1)
    expect(view(wb, 'Part of it').sheets[id]).toMatchObject({ hiddenRows: [[4, 10]], freeze: { rows: 2, cols: 2 }, filter: { range: parseRange('B12:K62'), columns: { 1: {} } }, print: { printArea: parseRange('B1:G32') } })
    const p = await saved(wb)
    expect(names(p)).toEqual(expect.arrayContaining(['Rows 1 Frozen!$5:$11', 'FilterData 1 Frozen!$B$12:$K$62', 'PrintArea 1 Frozen!$B$1:$G$32']))
    expect(parts(p)[1]).toContain('<autoFilter ref="B12:K62"><filterColumn colId="0">')
    cmd.deleteRows(wb, id, 4, 7)
    expect(view(wb, 'Part of it').sheets[id].hiddenRows).toBeUndefined()
    for (let i = 0; i < 3; i++) wb.undo()
    expect(JSON.stringify(wb.props.customViews)).toBe(was)
  })

  it('says what is not possible', async () => {
    const wb = await importXlsxFast(FILE), sheet = wb.sheets[1]
    expect(() => add(wb, ' ')).toThrow('Enter a name')
    expect(() => cmd.applyCustomView(wb, 'none')).toThrow('no longer exists')
    cmd.protectSheet(wb, sheet.id)
    // It is as in this view already.
    expect(cmd.applyCustomView(wb, view(wb, 'Part of it').id)).toBe(true)
    expect(cmd.applyCustomView(wb, view(wb, 'Everything').id)).toBe(false)
    expect(shown(wb, 1).rows).toEqual([[4, 8], [10, 59]])
    cmd.unprotectSheet(wb, sheet.id)
    cmd.createTable(wb, wb.sheets[0].id, parseRange('A1:C5')!)
    expect(cmd.customViewsBlocked(wb)).toContain('tables')
    expect(() => add(wb, 'x')).toThrow('tables')
    expect(() => cmd.applyCustomView(wb, view(wb, 'Everything').id)).toThrow('tables')
  })
})
