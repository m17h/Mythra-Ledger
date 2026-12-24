import { readFileSync } from 'node:fs'
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import * as cmd from '../../commands'
import * as obj from '../../commands/objects'
import { createEngine } from '../../engine'
import { parseRange } from '../../model/address'
import { placeAll, sheetAxes } from '../../shapes/place'
import type { ShapeDef } from '../../shapes/types'
import type { Workbook } from '../../model/workbook'
import { importXlsxFast } from '../fastImport'
import { saveLosses } from '../preserve'
import { Package } from '../preserve/fixture'
import { exportXlsx, importXlsx } from '../xlsx'

/** Made by Excel: scripts/excel/make-slicers.ps1. */
const FILE = new Uint8Array(readFileSync(new URL('./fixtures/slicers.xlsx', import.meta.url)))
const open = async (bytes: Uint8Array = FILE): Promise<Workbook> => { const wb = await importXlsxFast(bytes); createEngine(wb); return wb }
const again = async (wb: Workbook) => open(await exportXlsx(wb))
const saved = async (wb: Workbook) => { const p = await Package.open(await exportXlsx(wb)); expect(p.problems()).toEqual([]); return p }
/** The file as Excel left it, without anything the app adds for itself. */
const foreign = async (bytes: Uint8Array) => { const zip = await JSZip.loadAsync(bytes), n = 'xl/workbook.xml'; zip.file(n, (await zip.file(n)!.async('string')).replace(/<sheet [^>]*_Cellar_Metadata[^>]*\/>/, '')); return zip.generateAsync({ type: 'uint8array' }) }
const slicerOf = (wb: Workbook, name: string) => {
  for (const sheet of wb.sheets) for (const s of sheet.props.shapes ?? []) if (s.name === name) return { sheet, s }
  throw new Error(`no ${name}`)
}
const cacheOf = (wb: Workbook, name: string) => cmd.slicerCache(wb, slicerOf(wb, name).s.slicer!.cache)!
const items = (wb: Workbook, name: string) => cmd.slicerData(wb, [cacheOf(wb, name).id])[cacheOf(wb, name).id].items.map((x) => `${x.on ? '+' : '-'}${x.text}${x.data ? '' : '?'}`).join(' ')
const pick = (wb: Workbook, name: string, p: cmd.SlicerPick) => cmd.pickSlicer(wb, slicerOf(wb, name).sheet.id, slicerOf(wb, name).s.id, p)
/** Everything about slicers that a file has to bring back, by name. */
const state = (wb: Workbook) => wb.sheets.flatMap((sheet) => placeAll(sheet.props, sheetAxes(sheet)).map(({ ref, place }) => ({ s: ref.obj as ShapeDef, place })).filter(({ s }) => s.slicer).map(({ s, place }) => {
  const { cache, ...view } = s.slicer!, c = cmd.slicerCache(wb, cache)!, d = cmd.slicerData(wb, [cache])[cache]
  return { sheet: sheet.name, name: s.name, view, box: [place.x, place.y, place.w, place.h].map(Math.round), locked: s.locked, group: !!s.group, cache: { ...c, id: '', native: undefined, column: undefined, table: !!c.table, pivots: cmd.connectedPivots(wb, c).map((p) => p.pivot.name) }, data: { title: d.title, items: d.items, line: d.line } }
})).sort((a, b) => a.name!.localeCompare(b.name!))
const part = (p: Package, re: RegExp, has: string) => [...p.text].find(([n, x]) => re.test(n) && x.includes(has))?.[1] ?? ''

describe('a file of Excel', { timeout: 60_000 }, () => {
  it('gives its slicers and timelines to the model', async () => {
    const wb = await open()
    expect(wb.props.slicers!.map((c) => `${c.name}:${c.kind}:${c.table ? 'table' : c.pivots!.length}`).sort()).toEqual([
      'NativeTimeline_Date:timeline:2', 'Slicer_Date:slicer:table', 'Slicer_Online:slicer:1', 'Slicer_Qty:slicer:table', 'Slicer_Region1:slicer:1', 'Slicer_Region2:slicer:1', 'Slicer_Region:slicer:table', 'Slicer_Rep:slicer:2',
      'TL_Days:timeline:1', 'TL_Grouped:timeline:1', 'TL_Months:timeline:1', 'TL_Quarters:timeline:1', 'TL_Years:timeline:1'
    ])
    expect(items(wb, 'Region')).toBe('-East +North +South -West +(blank)')
    expect(items(wb, 'Rep')).toBe('+Ann -Bob +Cid +Dee +Eve')
    expect(items(wb, 'Region 1')).toMatch(/-South/)
    expect(slicerOf(wb, 'Qty').s.slicer).toMatchObject({ caption: 'How many', columns: 3, style: 'SlicerStyleDark2', rowHeight: 24 })
    expect(cacheOf(wb, 'Qty').noData).toBe('inPlace')
    expect(slicerOf(wb, 'Date').s).toMatchObject({ locked: false, slicer: { header: false } })
    expect(cacheOf(wb, 'Date').descending).toBe(true)
    expect(cacheOf(wb, 'Online').noData).toBe('hide')
    expect(slicerOf(wb, 'Online').s.group).toBeTruthy()
    expect(slicerOf(wb, 'When Quarters').s.slicer).toMatchObject({ level: 'quarters', scrollbar: false, selectionLabel: false, style: 'TimeSlicerStyleLight2', caption: 'By Quarters' })
    expect(cmd.slicerData(wb, [cacheOf(wb, 'When').id])[cacheOf(wb, 'When').id].line).toEqual({ min: 44927, max: 45657, from: 44958, to: 45291 })
    expect(wb.props.slicerStyles).toEqual([{ name: 'My slicers', kind: 'slicer', parts: { header: { fill: '#FFCC99' }, offData: { fill: '#CC6633' } } }])
    // Without a PivotTable there is nothing to show: kept as it is.
    expect(slicerOf(wb, 'Product').s.kind).toBe('other')
    expect(wb.names.map((n) => n.name)).toEqual(['Slicer_Product'])
  })

  it('goes back unchanged when nothing changed', async () => {
    const before = await Package.open(FILE), after = await saved(await open()), wb = await open()
    expect(await saveLosses(wb)).toEqual([])
    const texts = (p: Package, re: RegExp) => p.names(re).map((n) => p.text.get(n)).sort()
    for (const re of [/^xl\/slicers\/[^/]+$/, /^xl\/slicerCaches\/[^/]+$/, /^xl\/timelines\/[^/]+$/, /^xl\/timelineCaches\/[^/]+$/]) expect(texts(after, re)).toEqual(texts(before, re))
    expect(after.text.get('xl/workbook.xml')!.match(/<definedName [^>]*>#N\/A</g)).toHaveLength(14)
    expect(state(await again(wb))).toEqual(state(wb))
    expect(state(await open(await foreign(await exportXlsx(wb))))).toEqual(state(wb))
  })

  it('reads the same with the other importer', async () => {
    // diffSetup.ts compares the two.
    expect((await importXlsx(await exportXlsx(await open()))).props.slicers).toHaveLength(13)
  })
})

describe('changes to them', { timeout: 60_000 }, () => {
  it('a choice stands in table, PivotTable and slicer', async () => {
    const wb = await open()
    pick(wb, 'Region', { items: ['East'] })
    pick(wb, 'Rep', { items: ['Bob', 'Eve'] })
    pick(wb, 'When', { from: 45292, to: 45382 })
    pick(wb, 'Region 2', { items: ['North'] })
    pick(wb, 'When Years', { from: 44927, to: 45291 })
    pick(wb, 'Grouped dates', 'clear')
    const p = await saved(wb), next = await open(await foreign(await exportXlsx(wb)))
    expect(state(next)).toEqual(state(wb))
    expect(p.find(/xl\/tables\/table1/)).toContain('<filterColumn colId="1"><filters><filter val="East"/></filters></filterColumn>')
    expect(part(p, /slicerCaches/, 'name="Slicer_Rep"')).toMatch(/<items count="5"><i x="4"[^>]*\/><i x="2" s="1"\/><i x="0"[^>]*\/><i x="3" s="1"\/><i x="1"[^>]*\/><\/items>|<items count="5">(?:<i [^>]*>){5}/)
    expect(part(p, /timelineCaches/, 'name="NativeTimeline_Date"')).toContain('<selection startDate="2024-01-01T00:00:00" endDate="2024-03-31T00:00:00"/>')
    expect(part(p, /timelineCaches/, 'name="TL_Years"')).toContain('filterType="dateBetween"><selection startDate="2023-01-01T00:00:00" endDate="2023-12-31T00:00:00"/>')
    expect(part(p, /timelineCaches/, 'name="TL_Grouped"')).toMatch(/filterType="unknown"><bounds/)
    expect(part(p, /pivotTables\/[^/]+$/, 'name="PT_Years"')).toMatch(/<filter fld="0" type="dateBetween"[^>]*name="Date".*useWholeDay="1"/)
    // Undone, the file has its own state again.
    for (let i = 0; i < 6; i++) wb.undo()
    expect(state(await again(wb))).toEqual(state(await open()))
  })

  it('looks, settings, names, places and connections', async () => {
    const wb = await open(), { sheet, s } = slicerOf(wb, 'Region 1')
    cmd.setSlicerSettings(wb, sheet.id, s.id, { name: 'Slicer_Area', descending: true, customLists: false, noData: 'plain' }, { caption: 'Where & what', header: false, objectName: 'Area "1"' })
    cmd.setSlicerView(wb, sheet.id, [s.id], { columns: 2, style: 'SlicerStyleDark6', fixed: true, rowHeight: 30 })
    cmd.connectSlicer(wb, cacheOf(wb, 'Area "1"').id, cmd.slicerConnections(wb, cacheOf(wb, 'Area "1"').id).map((c) => c.id))
    cmd.setSlicerSettings(wb, slicerOf(wb, 'Rep').sheet.id, slicerOf(wb, 'Rep').s.id, { noData: 'hide' })
    cmd.showTimeline(wb, slicerOf(wb, 'When').sheet.id, slicerOf(wb, 'When').s.id, { level: 'days', scroll: 45000 })
    obj.updateObjects(wb, sheet.id, [{ id: s.id, place: { x: 700, y: 300, w: 200, h: 120 } }])
    const p = await saved(wb), next = await open(await foreign(await exportXlsx(wb)))
    expect(state(next)).toEqual(state(wb))
    expect(part(p, /slicers\/[^/]+$/, 'name="Rep"')).toMatch(/<slicer name="Area &quot;1&quot;" xr10:uid="[^"]*" cache="Slicer_Area" caption="Where &amp; what" style="SlicerStyleDark6" rowHeight="285750" columnCount="2" showCaption="0" lockedPosition="1"\/>/)
    expect(part(p, /slicerCaches/, 'name="Slicer_Area"')).toMatch(/<pivotTable tabId="2" name="PT1"\/><pivotTable tabId="2" name="PT2"\/>.*sortOrder="descending" customListSort="0" crossFilter="none"/)
    expect(part(p, /drawings\/drawing/, 'Area')).toMatch(/<sle:slicer [^>]*name="Area &quot;1&quot;"/)
    expect(part(p, /slicerCaches/, 'name="Slicer_Rep"')).toContain('slicerCacheHideItemsWithNoData')
    expect(p.text.get('xl/workbook.xml')).toContain('<definedName name="Slicer_Area">#N/A</definedName>')
  })

  it('deleted ones are gone, with their entries; the others stay', async () => {
    const wb = await open(), data = wb.getSheetByName('Data')!, pivots = wb.getSheetByName('Pivots')!
    obj.deleteObjects(wb, data.id, data.props.shapes!.map((s) => s.id))
    obj.deleteObjects(wb, pivots.id, [slicerOf(wb, 'When').s.id])
    expect(await saveLosses(wb)).toEqual([])
    const p = await saved(wb)
    expect(p.sheet('Data')).not.toContain('slicerList')
    expect(p.sheet('Pivots')).not.toContain('timelineRef')
    expect(p.sheet('Pivots')).toContain('slicerList')
    expect(p.text.get('xl/workbook.xml')).not.toMatch(/x15:slicerCaches|NativeTimeline_Date|Slicer_Qty/)
    expect(p.names(/slicerCaches\//)).toHaveLength(5)
    wb.undo(); wb.undo()
    expect(state(await again(wb))).toEqual(state(await open()))
  })

  it('goes with its table and its PivotTable', async () => {
    const wb = await open(), page = wb.getSheetByName('Page')!
    cmd.deletePivot(wb, page.id, page.props.pivots![0].id)
    expect(await saveLosses(wb)).toEqual([])
    const p = await saved(wb)
    expect(p.sheet('Page')).not.toContain('slicerList')
    expect(part(p, /drawings\/drawing/, 'name="Box"')).not.toContain('sle:slicer')
    cmd.deleteTableColumns(wb, wb.getSheetByName('Data')!.props.tables[0].id, 1, 1)
    expect(state(await again(wb)).map((s) => s.name)).not.toContain('Region')
  })

  it('a renamed column and table, and moved columns', async () => {
    const wb = await open(), t = wb.getSheetByName('Data')!.props.tables[0]
    cmd.renameTable(wb, t.id, 'Orders')
    cmd.setCellInput(wb, wb.getSheetByName('Data')!.id, 0, 1, 'Area')
    cmd.insertTableColumns(wb, t.id, 0, 2)
    const p = await saved(wb), next = await open(await foreign(await exportXlsx(wb)))
    expect(cmd.slicerTitle(next, cacheOf(next, 'Region'))).toBe('Area')
    expect(slicerOf(next, 'Region').s.slicer!.caption).toBeUndefined()
    expect(part(p, /slicerCaches/, 'name="Slicer_Region"')).toMatch(/sourceName="Area".*tableId="1" column="2"/)
    pick(next, 'Region', { items: ['West'] })
    expect(next.getSheetByName('Data')!.props.tables[0].filter!.columns).toEqual({ 3: { values: ['West'] } })
  })

  it('copies of sheets have slicers of their own', async () => {
    const wb = await open()
    cmd.duplicateSheet(wb, wb.getSheetByName('Data')!.id)
    cmd.duplicateSheet(wb, wb.getSheetByName('Pivots')!.id)
    const next = await open(await foreign(await exportXlsx(wb)))
    await saved(wb)
    expect(next.props.slicers).toHaveLength(19)
    expect(state(next)).toEqual(state(wb))
    const copy = next.sheets.filter((s) => s.props.pivots?.some((p) => p.name.startsWith('PT') && s.name.startsWith('Pivots')))[1]
    const rep = copy.props.shapes!.find((s) => s.name?.startsWith('Rep'))!
    cmd.pickSlicer(next, copy.id, rep.id, { items: ['Ann'] })
    expect(items(next, 'Rep')).toBe('+Ann -Bob +Cid +Dee +Eve')
  })
})

describe('new ones', { timeout: 60_000 }, () => {
  const make = () => {
    const rows = [['Region', 'Item', 'Day', 'Qty'], ['East', 'Fig', 45300, 1], ['West', 'Fig', 45400, 2], ['East', 'Pear & <Co>', 45700, 3], [null, 'Fig', 45500, 4]] as const
    return (async () => {
      const wb = await importXlsxFast(await exportXlsx(await (async () => { const { book } = await import('../../engine/testutil'); const cells: Record<string, string | number> = {}; rows.forEach((r, i) => r.forEach((v, c) => { if (v !== null) cells[`${'ABCD'[c]}${i + 1}`] = v })); return book(cells).wb })()))
      createEngine(wb)
      const s = wb.sheets[0]
      cmd.formatRange(wb, s.id, parseRange('C2:C5')!, { numberFormat: 'm/d/yyyy' })
      cmd.createTable(wb, s.id, parseRange('A1:D5')!, { headerRow: true, name: 'T' } as never)
      const p = cmd.createPivot(wb, { source: { sheetId: s.id, range: parseRange('A1:D5')!, table: s.props.tables[0].id }, newSheet: true, rows: [{ field: 'Region' }], values: [{ field: 'Qty', agg: 'sum' }] })
      const q = cmd.createPivot(wb, { source: { sheetId: s.id, range: parseRange('A1:D5')!, table: s.props.tables[0].id }, newSheet: true, rows: [{ field: 'Item' }], values: [{ field: 'Qty', agg: 'sum' }] })
      return { wb, s, p, q }
    })()
  }

  it('in a workbook that has nothing of Excel', async () => {
    const { wb, s, p, q } = await make()
    const [a, b] = cmd.insertSlicers(wb, s.id, { target: { table: s.props.tables[0].id }, fields: ['Item', 'Region'] })
    const [c] = cmd.insertSlicers(wb, p.sheetId, { target: { pivot: p.pivot.id }, fields: ['Item'] })
    const [d] = cmd.insertSlicers(wb, p.sheetId, { target: { pivot: p.pivot.id }, fields: ['Day'], timeline: true })
    const [e] = cmd.insertSlicers(wb, q.sheetId, { target: { pivot: q.pivot.id }, fields: ['Region'] })
    cmd.pickSlicer(wb, s.id, a, { items: ['Pear & <Co>'] })
    cmd.setSlicerView(wb, s.id, [b], { style: 'SlicerStyleOther1' })
    cmd.connectSlicer(wb, slicerCacheOf(wb, c), [p.pivot.id, q.pivot.id])
    cmd.pickSlicer(wb, p.sheetId, c, { items: ['Fig'] })
    cmd.pickSlicer(wb, p.sheetId, d, { from: 45292, to: 45657 })
    cmd.setSlicerSettings(wb, q.sheetId, e, { noData: 'hide' })
    expect(await saveLosses(wb)).toEqual([])
    const out = await saved(wb), next = await open(await foreign(await exportXlsx(wb)))
    expect(state(next)).toEqual(state(wb))
    expect(out.names(/slicerCaches\//)).toHaveLength(4)
    const ids = [...out.text].filter(([n]) => /slicerCaches|timelineCaches/.test(n)).flatMap(([, x]) => [...x.matchAll(/pivotCacheId="(\d+)"/g)].map((m) => m[1]))
    expect(new Set(ids).size).toBe(1)
    expect(part(out, /pivotCacheDefinition/, ids[0])).toContain(`pivotCacheId="${ids[0]}"`)
    // Excel does not open the file when these stand in another order.
    const at = ['BBE1A952', 'D0CA8CA8', '46BE6895'].map((u) => out.text.get('xl/workbook.xml')!.indexOf(`{${u}`))
    expect(at.every((x, i) => x > (at[i - 1] ?? 0))).toBe(true)
    // Saved twice, the same again.
    expect(state(await again(next))).toEqual(state(wb))
  })

  it('of a PivotTable whose source column was renamed or removed since', async () => {
    const wb = await open(), data = wb.getSheetByName('Data')!
    pick(wb, 'Rep', { items: ['Bob', 'Eve'] })
    cmd.setCellInput(wb, data.id, 0, 1, 'Area')
    // The cache keeps the old name until it is refreshed, as in Excel.
    expect(await saveLosses(wb)).toEqual([])
    const next = await open(await foreign(await exportXlsx(wb)))
    expect(next.getSheetByName('Pivots')!.props.pivots!.map((p) => p.name).sort()).toEqual(['PT1', 'PT2'])
    expect(items(next, 'Rep')).toBe('-Ann +Bob -Cid -Dee +Eve')
    expect(part(await saved(wb), /slicerCaches/, 'sourceName="Rep"')).not.toContain('nd=')
    cmd.deleteCols(wb, data.id, 1, 1)
    expect(await saveLosses(wb)).toEqual([])
    const last = await open(await foreign(await exportXlsx(wb)))
    expect(last.getSheetByName('Pivots')!.props.pivots!.map((p) => p.name).sort()).toEqual(['PT1', 'PT2'])
  })

  it('go on listing items deleted from the source data, unless they are not wanted', async () => {
    let wb = await open()
    const data = wb.getSheetByName('Data')!, pivots = wb.getSheetByName('Pivots')!, table = data.props.tables[0], col = table.columns.findIndex((c) => c.name === 'Rep') + table.range.start.col
    const [own] = cmd.insertSlicers(wb, pivots.id, { target: { pivot: pivots.props.pivots![0].id }, fields: ['Product'] })
    pick(wb, 'Rep', 'clear')
    expect(items(wb, 'Rep')).toBe('+Ann +Bob +Cid +Dee +Eve')
    const change = (from: string, to: string, c = col) => { for (let r = 1; r <= table.range.end.row; r++) if (data.getValue(r, c) === from) cmd.setCellInput(wb, data.id, r, c, to) }
    change('Bob', 'Dee')
    cmd.refreshAllPivots(wb)
    expect(items(wb, 'Rep')).toBe('+Ann +Cid +Dee +Eve +Bob?')
    // Only a refresh takes notice of what is new; from then on it is remembered too.
    change('Eve', 'Zed')
    cmd.refreshAllPivots(wb)
    change('Zed', 'Ann')
    cmd.refreshAllPivots(wb)
    expect(items(wb, 'Rep')).toBe('+Ann +Cid +Dee +Bob? +Eve? +Zed?')
    pick(wb, 'Rep', { items: ['Ann'] })
    expect(items(wb, 'Rep')).toBe('+Ann -Cid -Dee -Bob? -Eve? -Zed?')
    const product = table.columns.findIndex((c) => c.name === 'Product') + table.range.start.col, gone = String(data.getValue(1, product))
    change(gone, 'New product', product)
    cmd.refreshAllPivots(wb)
    const mine = (w: Workbook) => { const c = w.getSheetByName('Pivots')!.props.shapes!.filter((s) => s.slicer).map((s) => cmd.slicerData(w, [s.slicer!.cache])[s.slicer!.cache]).find((d) => d.title === 'Product')!; return c.items.filter((x) => x.label === gone).map((x) => x.data) }
    expect(mine(wb)).toEqual([false])
    const p = await saved(wb)
    expect(part(p, /pivotCacheDefinition/, '<s v="Zed"/>')).toContain('<s v="Bob"/>')
    expect(part(p, /slicerCaches/, 'sourceName="Rep"').match(/nd="1"/g)).toHaveLength(3)
    wb = await open(await foreign(await exportXlsx(wb)))
    expect(items(wb, 'Rep')).toBe('+Ann -Cid -Dee -Bob? -Eve? -Zed?')
    expect(mine(wb)).toEqual([false])
    void own
    const { sheet, s } = slicerOf(wb, 'Rep')
    cmd.setSlicerSettings(wb, sheet.id, s.id, { showDeleted: false })
    expect(items(wb, 'Rep')).toBe('+Ann -Cid -Dee')
    expect(part(await saved(wb), /slicerCaches/, 'sourceName="Rep"')).toContain('showMissing="0"')
    wb = await again(wb)
    expect(items(wb, 'Rep')).toBe('+Ann -Cid -Dee')
    cmd.setSlicerSettings(wb, slicerOf(wb, 'Rep').sheet.id, slicerOf(wb, 'Rep').s.id, { showDeleted: undefined })
    expect(items(wb, 'Rep')).toBe('+Ann -Cid -Dee -Bob? -Eve? -Zed?')
  })

  it('beside those of a file, on its PivotTables', async () => {
    const wb = await open(), pivots = wb.getSheetByName('Pivots')!, data = wb.getSheetByName('Data')!
    const [a] = cmd.insertSlicers(wb, pivots.id, { target: { pivot: pivots.props.pivots![0].id }, fields: ['Online'] })
    cmd.insertSlicers(wb, data.id, { target: { table: data.props.tables[0].id }, fields: ['Rep', 'Region'] })
    const years = wb.getSheetByName('TL Years')!
    cmd.insertSlicers(wb, years.id, { target: { pivot: years.props.pivots![0].id }, fields: ['Product'] })
    cmd.pickSlicer(wb, pivots.id, a, { items: ['TRUE'] })
    const p = await saved(wb), next = await open(await foreign(await exportXlsx(wb)))
    expect(state(next)).toEqual(state(wb))
    expect(next.props.slicers).toHaveLength(16)
    expect(p.sheet('Pivots').match(/slicerList/g)).toHaveLength(2)
    expect(part(p, /slicers\/[^/]+$/, 'name="Rep"').match(/<slicer /g)!.length).toBeGreaterThan(2)
  })
})
const slicerCacheOf = (wb: Workbook, id: string) => wb.sheets.flatMap((s) => s.props.shapes ?? []).find((s) => s.id === id)!.slicer!.cache
