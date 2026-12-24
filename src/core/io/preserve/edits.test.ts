import { describe, expect, it } from 'vitest'
import { importXlsx } from '..'
import { importXlsxFast } from '../fastImport'
import { exportLeanPackage } from '../save/prepare'
import { THEME1_XML } from '../save/theme1'
import { createEngine } from '../../engine'
import * as cmd from '../../commands'
import * as obj from '../../commands/objects'
import { Workbook } from '../../model/workbook'
import { cellKey, parseRange } from '../../model/address'
import { everythingFile, Package, PERSON, THREAD, VBA_BYTES, X14_RULE, zipFiles, type FixtureOptions } from './fixture'
import { keptObject, claimElement, claimExt, claimPart, keptParts, keptText, lossText, saveLosses } from '.'

const concat = (d: Uint8Array | Uint8Array[]) => { const l = Array.isArray(d) ? d : [d]; const out = new Uint8Array(l.reduce((n, x) => n + x.length, 0)); let at = 0; for (const x of l) { out.set(x, at); at += x.length } return out }
const bytesOf = async (wb: Workbook, format?: 'xlsx' | 'xlsm') => zipFiles(Object.fromEntries((await exportLeanPackage(wb, undefined, format)).map((p) => [p.name, concat(p.data)])))
const open = async (opts: FixtureOptions = {}) => {
  const wb = await importXlsxFast(await everythingFile(THEME1_XML, opts))
  createEngine(wb)
  // The file is protected (its edit ranges stay); these tests edit what protection covers.
  cmd.unprotectWorkbook(wb, undefined, { origin: 'import' })
  for (const s of wb.sheets) cmd.unprotectSheet(wb, s.id, undefined, { origin: 'import' })
  wb.clearHistory()
  return wb
}
/** Save, check the package, and make sure the result opens and saves again without a complaint. */
const saved = async (wb: Workbook, format?: 'xlsx' | 'xlsm') => {
  const bytes = await bytesOf(wb, format)
  const p = await Package.open(bytes)
  expect(p.problems()).toEqual([])
  const again = await importXlsx(bytes)
  expect((await Package.open(await bytesOf(again, format))).problems()).toEqual([])
  return p
}
const id = (wb: Workbook, name: string) => wb.getSheetByName(name)!.id
const drawingOf = (p: Package, sheet: string) => p.text.get(p.related(p.sheetPart(sheet), 'drawing')[0]) ?? ''
const rowsOf = (drawing: string, name: string) => {
  const at = drawing.indexOf(`name="${name}"`), from = drawing.lastIndexOf('<xdr:from>', at)
  return [...drawing.slice(from, at).matchAll(/<xdr:row>(\d+)</g)].map((m) => Number(m[1]))
}

describe('preserved content follows structural edits', { timeout: 60_000 }, () => {
  it('moves with inserted rows', async () => {
    const wb = await open()
    cmd.insertRows(wb, id(wb, 'Data'), 1, 2)
    expect(await saveLosses(wb)).toEqual([])
    const p = await saved(wb), data = p.sheet('Data')
    for (const s of ['protectedRange sqref="B4:B8"', '<inputCells r="B4"', '<cellWatch r="C7"', 'ignoredError sqref="B4:B8 C5"', '<autoFilter ref="A1:C8"', '<xm:sqref>B4:B8</xm:sqref>', 'sqref="C4:C8"', '<formula>AND(TODAY()-C4&gt;1)</formula>', '<xdr:row xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing">51</xdr:row>']) expect(data).toContain(s)
    const drawing = drawingOf(p, 'Data')
    expect(rowsOf(drawing, 'Back Shape')).toEqual([3, 6])
    expect(rowsOf(drawing, 'Logo')).toEqual([7, 10])
    expect(rowsOf(drawing, 'Sales Chart')).toEqual([11, 22])
    expect(rowsOf(drawing, 'Waterfall')).toEqual([37, 47])
    expect(drawing).toContain('textlink="Data!$A$7"')
    const chart = p.text.get(p.related(p.related(p.sheetPart('Data'), 'drawing')[0], 'chart')[0])!
    expect(chart).toContain('<c:f>Data!$B$4:$B$8</c:f>')
    expect(chart).toContain('<c:trendline>')
    expect(p.find(/chartEx/)).toContain('Data!$B$4:$B$8')
    expect(p.find(/ctrlProps/)).toContain('fmlaLink="$A$7"')
    expect(p.find(/pivotCacheDefinition1.xml$/)).toContain('ref="A1:B8"')
    expect(p.find(/threadedComments/)!.match(/ref="C6"/g)).toHaveLength(2)
    const vml = p.text.get(p.rels(p.sheetPart('Data')).find((r) => r.id === 'rIdCellarNotes')!.part!)!
    expect(vml).toContain('<x:FmlaLink>$A$7</x:FmlaLink>')
    expect(vml).toMatch(/<x:Anchor>8, 0, 51, 0, 10, 0, 52, 0</)
    expect(vml).toContain('<x:Row>4</x:Row>')
    expect(data).toContain('<f>[1]Sheet1!A1+1</f>')
  })

  it('moves back with undo', async () => {
    const wb = await open()
    const before = (await saved(wb)).sheet('Data')
    cmd.insertRows(wb, id(wb, 'Data'), 1, 2)
    cmd.deleteCols(wb, id(wb, 'Data'), 0, 1)
    wb.undo(); wb.undo()
    expect(wb.structuralLog).toEqual([])
    expect((await saved(wb)).sheet('Data')).toBe(before)
    wb.redo(); wb.undo()
    expect((await saved(wb)).sheet('Data')).toBe(before)
  })

  it('shrinks with deleted rows and columns', async () => {
    const wb = await open()
    cmd.deleteRows(wb, id(wb, 'Data'), 1, 2) // rows 2-3: C3's note, B2 scenario cell
    const p = await saved(wb), data = p.sheet('Data')
    expect(data).toContain('protectedRange sqref="B2:B4"')
    expect(data).not.toContain('<scenario')
    expect(data).toContain('<cellWatch r="C3"')
    expect(rowsOf(drawingOf(p, 'Data'), 'Back Shape')).toEqual([1, 2])
    expect(p.find(/pivotCacheDefinition1.xml$/)).toContain('ref="A1:B4"')
    cmd.deleteCols(wb, id(wb, 'Data'), 1, 1)
    const q = await saved(wb)
    expect(q.sheet('Data')).not.toContain('<protectedRange ')
    expect(q.sheet('Data')).toContain('<cellWatch r="B3"')
  })

  it('follows renamed and moved sheets', async () => {
    const wb = await open()
    cmd.renameSheet(wb, id(wb, 'Data'), "Bob's data")
    cmd.renameSheet(wb, id(wb, 'Report'), 'Pivot')
    wb.moveSheet(id(wb, 'Pivot'), 0)
    expect(await saveLosses(wb)).toEqual([])
    const p = await saved(wb), book = p.text.get('xl/workbook.xml')!
    expect([...book.matchAll(/<sheet [^>]*?name="([^"]*)"/g)].map((m) => m[1]).slice(0, 4)).toEqual(['Pivot', 'Bob&apos;s data', 'Lists', 'Chart1'].map((s) => expect.stringMatching(new RegExp(`^${s.replace('&apos;', "(?:'|&apos;|&#39;)")}$`))))
    expect(p.find(/pivotCacheDefinition1.xml$/)).toMatch(/sheet="Bob(?:'|&apos;|&#39;)s data"/)
    expect(p.find(/chartEx/)).toMatch(/(?:'|&apos;)Bob(?:''|&apos;&apos;)s data(?:'|&apos;)!\$B\$2:\$B\$6/)
    expect(p.find(/slicerCaches/)).toContain('tabId="9"')
    expect(book).toMatch(/sheetId="9" name="Pivot"/)
    // Names keep their scope although the sheet stands elsewhere now.
    expect(book).toMatch(/_xlnm\.Criteria" localSheetId="0"/)
    expect(book).toContain('activeTab="2"')
  })

  it('copies with a duplicated sheet, without breaking what can only exist once', async () => {
    const wb = await open()
    cmd.duplicateSheet(wb, id(wb, 'Data'))
    cmd.duplicateSheet(wb, id(wb, 'Report'))
    const copy = wb.sheets.find((s) => s.name.startsWith('Data ') || s.name === 'Data2' || (s.name.startsWith('Data') && s.name !== 'Data'))!
    cmd.insertRows(wb, copy.id, 1, 1)
    const p = await saved(wb)
    expect(rowsOf(drawingOf(p, 'Data'), 'Back Shape')).toEqual([1, 4])
    expect(rowsOf(drawingOf(p, copy.name), 'Back Shape')).toEqual([2, 5])
    expect(p.sheet(copy.name)).toContain('protectedRange sqref="B3:B7"')
    expect(p.sheet(copy.name)).not.toContain('slicerList')
    expect(drawingOf(p, copy.name)).not.toContain('name="Region"')
    expect(drawingOf(p, 'Data')).toContain('name="Region"')
    expect(p.names(/pivotTables\/[^/]+\.xml$/)).toHaveLength(2)
    expect(p.names(/pivotCacheDefinition[^/]*\.xml$/)).toHaveLength(1)
    // The copied check box has an id of its own, the same in all three places.
    const shape = /shapeId="(\d+)"/.exec(p.sheet(copy.name))![1]
    expect(p.sheet('Data')).toContain('shapeId="1025"')
    expect(shape).not.toBe('1025')
    expect(drawingOf(p, copy.name)).toContain(`id="${shape}" name="Check Box 1"`)
    expect(drawingOf(p, copy.name)).toContain(`spid="_x0000_s${shape}"`)
    expect(p.text.get(p.rels(p.sheetPart(copy.name)).find((r) => r.id === 'rIdCellarNotes')!.part!)).toContain(`id="_x0000_s${shape}"`)
    // Threads: own ids in the copy.
    const threads = p.names(/threadedComments\/[^/]+\.xml$/).map((n) => p.text.get(n)!)
    expect(threads).toHaveLength(2)
    expect(threads.filter((t) => t.includes(THREAD))).toHaveLength(1)
    expect(wb.preserved!.sheets.size).toBe(3)
  })

  it('goes with a deleted sheet', async () => {
    const wb = await open()
    cmd.deleteSheet(wb, id(wb, 'Report'))
    const losses = await saveLosses(wb)
    expect(losses.map((l) => l.kind)).toEqual(['slicer'])
    expect(lossText(losses[0])).toBe('Slicers and timelines whose PivotTable or table is gone (on “Data”)')
    const p = await saved(wb)
    expect(p.names(/pivot|slicer/)).toEqual([])
    expect(p.text.get('xl/workbook.xml')).not.toMatch(/pivotCache|slicerCache/)
    expect(drawingOf(p, 'Data')).not.toContain('name="Region"')
    cmd.deleteSheet(wb, id(wb, 'Data'))
    const q = await saved(wb)
    expect(q.names(/threaded|ctrlProps|chartEx|diagrams/)).toEqual([])
    expect(q.text.get('xl/workbook.xml')).toContain('name="Chart1"')
    wb.undo(); wb.undo()
    expect(await saveLosses(wb)).toEqual([])
    expect((await saved(wb)).names(/pivotTables\/[^/]+\.xml$/)).toHaveLength(1)
  })

  it('keeps a bitmap that a picture shares with a shape', async () => {
    const wb = await open({ edit: (f) => {
      const d = f['xl/drawings/drawing1.xml'] as string, logo = /name="Logo"[\s\S]*?r:embed="([^"]+)"/.exec(d)![1]
      f['xl/drawings/drawing1.xml'] = d.replace(/(name="Back Shape"[\s\S]*?<xdr:spPr>)/, `$1<a:blipFill xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><a:blip r:embed="${logo}"/><a:stretch/></a:blipFill>`)
    } })
    const p = await saved(wb), part = p.related(p.sheetPart('Data'), 'drawing')[0]
    const id = /<a:blipFill[^>]*><a:blip r:embed="([^"]+)"/.exec(p.text.get(part)!)![1]
    expect(p.rels(part).find((r) => r.id === id)?.part).toMatch(/media\/.*\.png$/)
  })

  it('keeps a chart sheet in its place when the sheet before it goes', async () => {
    const wb = await open()
    cmd.deleteSheet(wb, id(wb, 'Lists'))
    const book = (await saved(wb)).text.get('xl/workbook.xml')!
    expect([...book.matchAll(/<sheet [^>]*?name="([^"]*)"/g)].map((m) => m[1]).slice(0, 3)).toEqual(['Data', 'Chart1', 'Report'])
  })

  it('reports a PivotTable whose report was cut, and leaves its values', async () => {
    const wb = await open()
    cmd.insertRows(wb, id(wb, 'Report'), 3, 1)
    const losses = await saveLosses(wb)
    expect(losses.map((l) => l.kind).sort()).toEqual(['pivot', 'slicer'])
    const p = await saved(wb)
    expect(p.names(/pivot/)).toEqual([])
    expect(p.sheet('Report')).toContain('Grand Total')
    // Above it, the report just moves.
    wb.undo()
    cmd.insertRows(wb, id(wb, 'Report'), 0, 1)
    expect(await saveLosses(wb)).toEqual([])
    expect((await saved(wb)).find(/pivotTables\/pivot/)).toContain('ref="A4:B6"')
  })

  it('follows cells that were cut and pasted', async () => {
    const wb = await open(), data = id(wb, 'Data')
    cmd.moveRange(wb, data, parseRange('B2:B6')!, data, { row: 19, col: 4 })
    const p = await saved(wb)
    expect(p.sheet('Data')).toContain('protectedRange sqref="E20:E24"')
    expect(p.find(/chartEx/)).toContain('Data!$E$20:$E$24')
  })
})

describe('preserved content and other edits', { timeout: 60_000 }, () => {
  it('drops formatting inside a text when the text changes', async () => {
    const wb = await open(), data = id(wb, 'Data')
    cmd.setCellInput(wb, data, 6, 0, 'plain now')
    cmd.formatRange(wb, data, parseRange('B7')!, { fill: { color: '#FFFF00', pattern: 'solid' } })
    const x = (await saved(wb)).sheet('Data')
    expect(x).toMatch(/r="A7"[^>]*>(?:<is><t>|<v>)?plain now|plain now/)
    expect(x).not.toContain('bold </t>')
    expect(x).toContain('inline </t></r>') // new fill, same text
  })

  it('writes an edited chart into its own part, with every detail the edit did not touch', async () => {
    const wb = await open(), s = wb.getSheetByName('Data')!
    const chart = (p: Package) => p.text.get(p.related(p.related(p.sheetPart('Data'), 'drawing')[0], 'chart')[0])!
    const before = chart(await saved(wb))
    obj.updateChart(wb, s.id, s.props.charts[0].id, { title: 'New title' })
    expect(await saveLosses(wb)).toEqual([])
    const p = await saved(wb)
    expect(drawingOf(p, 'Data')).toContain('name="Back Shape"')
    expect(chart(p)).toContain('New title')
    // The part still has its style part, and the plot is as it was.
    expect(p.related(p.related(p.related(p.sheetPart('Data'), 'drawing')[0], 'chart')[0], 'chartStyle')).toHaveLength(1)
    const plot = (x: string) => /<c:trendline>[\s\S]*?<\/c:trendline>/.exec(x)![0]
    expect(plot(chart(p))).toBe(plot(before))
    wb.undo()
    expect(chart(await saved(wb))).toBe(before)
  })

  it('moves a chart without touching its details', async () => {
    const wb = await open(), s = wb.getSheetByName('Data')!, c = s.props.charts[0]
    obj.setObjectAnchors(wb, s.id, new Map([[c.id, { from: { row: 60, col: 1, dx: 0, dy: 0 }, to: { row: 70, col: 5, dx: 0, dy: 0 } }]]))
    expect(await saveLosses(wb)).toEqual([])
    const p = await saved(wb)
    expect(rowsOf(drawingOf(p, 'Data'), 'Sales Chart')).toEqual([60, 70])
    expect(p.text.get(p.related(p.related(p.sheetPart('Data'), 'drawing')[0], 'chart')[0])).toContain('<c:trendline>')
  })

  it('keeps the stacking order among shapes when objects are added and reordered', async () => {
    const wb = await open(), s = wb.getSheetByName('Data')!
    const order = async () => [...drawingOf(await saved(wb), 'Data').replace(/<mc:Fallback>[\s\S]*?<\/mc:Fallback>/g, '').matchAll(/<xdr:cNvPr\b[^>]*?name="([^"]*)"/g)].map((m) => m[1])
    obj.reorderObject(wb, s.id, s.props.images[0].id, 'front')
    expect((await order()).at(-1)).toBe('Logo')
    obj.reorderObject(wb, s.id, s.props.images[0].id, 'back')
    expect((await order())[0]).toBe('Logo')
    obj.reorderObject(wb, s.id, s.props.images[0].id, 'forward')
    // One step forward passes the next object, which is a shape of the file.
    expect((await order()).slice(0, 4)).toEqual(['Back Shape', 'Logo', 'Sales Chart', 'Text Box 1'])
    obj.addImage(wb, s.id, { src: s.props.images[0].src, anchor: s.props.images[0].anchor })
    expect((await order()).at(-1)).toMatch(/^Picture/)
  })

  it('keeps the value of formulas that refer to other workbooks', async () => {
    const wb = await open()
    wb.engine!.recalculate(true)
    expect(wb.getSheetByName('Data')!.getCell(6, 2)?.value).toBe(43)
  })

  it('writes an edited thread, with what older programs show of it', async () => {
    const wb = await open(), s = wb.getSheetByName('Data')!
    expect(s.comments.get(cellKey(3, 2))).toMatchObject({ id: THREAD, person: PERSON, author: 'Ann', text: 'hello', date: '2024-01-01T00:00:00.00Z', replies: [{ author: 'Ann', text: 'reply' }] })
    cmd.editComment(wb, s.id, { row: 3, col: 2 }, THREAD, 'something else')
    cmd.resolveComment(wb, s.id, { row: 3, col: 2 }, true)
    expect(await saveLosses(wb)).toEqual([])
    const p = await saved(wb)
    expect(p.find(/threadedComments/)).toContain(`<threadedComment ref="C4" dT="2024-01-01T00:00:00.00" personId="${PERSON}" id="${THREAD}" done="1"><text>something else</text>`)
    expect(p.find(/comments\d*\.xml$/)).toContain('Comment:\n    something else\nReply:\n    reply</t>')
    expect(p.find(/persons/)).toContain(`<person displayName="Ann" id="${PERSON}" userId="ann" providerId="None"/>`)
  })
})

describe('what a save would lose', { timeout: 60_000 }, () => {
  it('is nothing for plain workbooks and untouched files', async () => {
    const plain = new Workbook()
    expect(await saveLosses(plain)).toEqual([])
    expect((await importXlsxFast(await bytesOf(plain))).preserved).toBeUndefined()
    expect(await saveLosses(await open())).toEqual([])
    expect(await saveLosses(await open({ macros: true }), { format: 'xlsm' })).toEqual([])
    expect(await saveLosses(await open({ macros: true }))).toEqual([])
  })

  it('names macros when they are saved as .xlsx, and the file has none', async () => {
    const wb = await open({ macros: true })
    expect((await saveLosses(wb, { format: 'xlsx' })).map((l) => l.kind)).toEqual(['macros'])
    const p = await saved(wb, 'xlsx')
    expect(p.names(/vba/)).toEqual([])
    expect(p.text.get('[Content_Types].xml')).not.toContain('macroEnabled')
    expect(drawingOf(p, 'Data')).not.toContain('Button1_Click')
    const q = await saved(wb, 'xlsm')
    expect(q.bytes.get('xl/vbaProject.bin')).toEqual(VBA_BYTES)
  })

  it('names a digital signature and pictures no file can hold', async () => {
    const wb = await open({ edit: (f) => {
      f['_rels/.rels'] = (f['_rels/.rels'] as string).replace('</Relationships>', '<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/origin" Target="_xmlsignatures/origin.sigs"/></Relationships>')
      f['_xmlsignatures/origin.sigs'] = ''
    } })
    const s = wb.sheets[0]
    obj.addImage(wb, s.id, { src: 'data:image/webp;base64,AAAA', anchor: { from: { row: 0, col: 0 }, to: { row: 1, col: 1 } } as never })
    expect((await saveLosses(wb)).map((l) => l.kind)).toEqual(['signature', 'picture'])
  })

  it('accepts odd part names and files with loose ends', async () => {
    const rel = (id: string, target: string) => `<Relationship Id="${id}" Type="http://example.com/relationships/extra" Target="${target}"/>`
    const wb = await open({ edit: (f) => {
      f['_rels/.rels'] = (f['_rels/.rels'] as string).replace('</Relationships>', `${rel('rIdX1', 'extra%20data/Mein%20Blatt%20%C3%A9.xml')}${rel('rIdX2', '/extra data/missing.xml')}</Relationships>`)
      f['extra data/Mein Blatt é.xml'] = '<extra note="é"/>'
      f['[trash]/0000.dat'] = 'zzz'
    } })
    const p = await saved(wb)
    expect([...p.text.values()]).toContain('<extra note="é"/>')
    expect(p.names(/trash|missing/)).toEqual([])
  })

  it('says so when a file is in the strict format, and still opens and saves it', async () => {
    const strict = await open({ edit: (f) => { f['xl/workbook.xml'] = (f['xl/workbook.xml'] as string).replace('http://schemas.openxmlformats.org/spreadsheetml/2006/main', 'http://purl.oclc.org/ooxml/spreadsheetml/main') } })
    expect((await saveLosses(strict)).map(lossText).join()).toContain('Strict Open XML')
    expect(strict.sheets[0].getValue(1, 0)).toBe('North')
    await saved(strict)
  })
})

describe('tables of the file', { timeout: 60_000 }, () => {
  const COLOUR = '<filterColumn colId="1"><colorFilter dxfId="1"/></filterColumn>'
  const T = 'xl/tables/table1.xml', S = 'xl/worksheets/sheet1.xml'
  const change = (part: string, a: string | RegExp, b: string) => (f: Record<string, string | Uint8Array>) => {
    const next = (f[part] as string).replace(a, b)
    expect(next).not.toBe(f[part])
    f[part] = next
  }
  const coloured = () => open({ edit: change(T, '<autoFilter ref="E1:F3"/>', `<autoFilter ref="E1:F3">${COLOUR}</autoFilter>`) })
  const tableOf = (p: Package) => p.find(/xl\/tables\/[^/]+\.xml$/)!

  it('keep what the model has no field for through table commands', async () => {
    const wb = await coloured(), data = wb.getSheetByName('Data')!, t = data.props.tables[0].id
    cmd.insertTableRows(wb, t, 1, 2)
    cmd.insertTableColumns(wb, t, 5, 1, { names: ['New'] })
    const xml = tableOf(await saved(wb))
    for (const s of ['tableType="queryTable"', 'headerRowDxfId=', 'ref="E1:G5"', '<filterColumn colId="2"><colorFilter', 'name="K" queryTableFieldId="1" dataDxfId=', '<tableColumn id="4" name="New" ', 'name="V" queryTableFieldId="2"']) expect(xml).toContain(s)
    cmd.deleteTableColumns(wb, t, 6, 6)
    expect(tableOf(await saved(wb))).not.toContain('filterColumn')
  })

  it('take the fields of their query along', async () => {
    const wb = await open({ edit: change('xl/queryTables/queryTable1.xml', 'connectionId="1"/>', 'connectionId="1"><queryTableRefresh nextId="3"><queryTableFields count="2"><queryTableField id="1" name="K" tableColumnId="1"/><queryTableField id="2" name="V" tableColumnId="3"/></queryTableFields></queryTableRefresh></queryTable>') })
    const t = wb.getSheetByName('Data')!.props.tables[0].id
    const query = async () => (await saved(wb)).find(/queryTables\/[^/]+\.xml$/)!
    expect(await query()).toContain('nextId="3"')
    cmd.insertTableColumns(wb, t, 6, 1, { names: ['Extra'] })
    expect(await query()).toMatch(/nextId="4" unboundColumnsRight="1"><queryTableFields count="3">.*<queryTableField id="3" dataBound="0" tableColumnId="4"\/><\/queryTableFields><\//)
    expect(tableOf(await saved(wb))).toContain('<tableColumn id="4" name="Extra" uniqueName="4" queryTableFieldId="3"/>')
    cmd.deleteTableColumns(wb, t, 4, 4)
    expect(await query()).toContain('<queryTableField id="2" name="V" tableColumnId="3"/><queryTableField id="3" dataBound="0" tableColumnId="4"/></queryTableFields><queryTableDeletedFields count="1"><deletedField name="K"/></queryTableDeletedFields>')
    cmd.setTableOptions(wb, t, { headerRow: false })
    const p = await saved(wb)
    expect(p.text.get('xl/workbook.xml')!.match(/ExternalData_1/g)).toHaveLength(1)
    expect(p.text.get('xl/workbook.xml')).toContain('<definedName name="ExternalData_1" localSheetId="0" hidden="1">Data!$E$2:$E$3</definedName>')
    expect(await query()).toMatch(/headers="0"><queryTableRefresh .*headersInLastRefresh="0"/)
  })

  it('lose a criterion the model cannot apply only when it is cleared or replaced', async () => {
    const wb = await coloured(), data = wb.getSheetByName('Data')!, t = data.props.tables[0]
    const set = (filter: typeof t.filter) => wb.transact('f', () => wb.setSheetProp(data.id, 'tables', [{ ...t, filter }]), 'user')
    expect(tableOf(await saved(wb))).toMatch(/<filterColumn colId="1"><colorFilter dxfId="\d+"\/><\/filterColumn>/)
    set({ columns: { ...t.filter!.columns, 0: { values: ['a'] } } })
    expect(tableOf(await saved(wb))).toMatch(/<filterColumn colId="0"><filters><filter val="a"\/><\/filters><\/filterColumn><filterColumn colId="1"><colorFilter/)
    set({ columns: { 1: { values: ['2'] } } })
    expect(tableOf(await saved(wb))).toContain('<filterColumn colId="1"><filters><filter val="2"/></filters></filterColumn></autoFilter>')
    set(undefined)
    expect(tableOf(await saved(wb))).not.toContain('filterColumn')
  })

  it('stay tied to their slicer and to PivotTables that name them', async () => {
    const wb = await open({ edit: (f) => {
      // The plainest table there is: nothing in it is beyond the model.
      f[T] = (f[T] as string).replace(/ tableType="queryTable"| headerRowDxfId="2"| queryTableFieldId="\d"| dataDxfId="1"/g, '').replace('"House"', '"TableStyleLight1"')
      delete f['xl/tables/_rels/table1.xml.rels']
      delete f['xl/queryTables/queryTable1.xml']
      f['xl/slicerCaches/slicerCache1.xml'] = (f['xl/slicerCaches/slicerCache1.xml'] as string).replace(/<pivotTables>[\s\S]*<\/data>/, '<extLst><x:ext xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main" uri="{2F2917AC-EB37-4324-AD4E-5DD8C200BD13}" xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"><x15:tableSlicerCache tableId="4" column="1"/></x:ext></extLst>')
      change('xl/pivotCache/pivotCacheDefinition1.xml', 'ref="A1:B6" sheet="Data"', 'name="Sales"')(f)
    } })
    const t = wb.getSheetByName('Data')!.props.tables[0].id
    expect(await saveLosses(wb)).toEqual([])
    cmd.renameTable(wb, t, 'Revenue')
    const p = await saved(wb)
    expect(tableOf(p)).toMatch(/ id="4" name="Revenue" displayName="Revenue"/)
    expect(p.find(/slicerCaches/)).toContain('tableId="4"')
    expect(p.find(/pivotCacheDefinition1.xml$/)).toContain('<worksheetSource name="Revenue"/>')
    cmd.convertTableToRange(wb, t)
    expect((await saveLosses(wb)).map(lossText)).toEqual(['Slicers and timelines whose PivotTable or table is gone (on “Data”)'])
    expect((await saved(wb)).find(/slicerCaches/)).toBeUndefined()
  })

  it('push only the content below them', async () => {
    const wb = await open({ edit: change(S, 'protectedRange sqref="B2:B6"', 'protectedRange sqref="B2:B6 E5:F8 D5:F8"') })
    cmd.insertTableRows(wb, wb.getSheetByName('Data')!.props.tables[0].id, 1, 2)
    expect((await saved(wb)).sheet('Data')).toContain('protectedRange sqref="B2:B6 E7:F10 D5:D8 E7:F10"')
    cmd.deleteTableRows(wb, wb.getSheetByName('Data')!.props.tables[0].id, 1, 2)
    expect((await saved(wb)).sheet('Data')).toContain('protectedRange sqref="B2:B6 E5:F8 D5:D8 E5:F8"')
  })

  it('and the filter of a sheet: criteria follow inserted columns', async () => {
    const wb = await open()
    const data = wb.getSheetByName('Data')!
    cmd.insertCols(wb, data.id, 1, 1)
    expect((await saved(wb)).sheet('Data')).toMatch(/<autoFilter ref="A1:D6"><filterColumn colId="2"><colorFilter dxfId="\d+"\/><\/filterColumn>/)
    wb.transact('f', () => wb.setSheetProp(data.id, 'autoFilter', { ...data.props.autoFilter!, columns: {} }), 'user')
    expect((await saved(wb)).sheet('Data')).not.toContain('colorFilter')
  })
})

describe('claiming preserved content', { timeout: 60_000 }, () => {
  it('stops writing what the model has taken over', async () => {
    const wb = await open(), report = id(wb, 'Report'), data = id(wb, 'Data')
    const [pivot] = keptParts(wb, report, 'pivotTable')
    expect(await keptText(wb, pivot)).toContain('name="PivotTable1"')
    claimPart(wb, pivot)
    claimPart(wb, keptParts(wb, null, 'pivotCacheDefinition')[0])
    claimPart(wb, keptParts(wb, null, 'slicerCache')[0])
    claimPart(wb, keptParts(wb, data, 'slicer')[0])
    expect((wb.getSheet(data)!.props.shapes ?? []).filter((s) => s.kind === 'other').map((s) => s.z)).toEqual([4, 5, 6, 7])
    claimElement(wb, data, 'customProperties')
    claimElement(wb, null, 'customWorkbookViews')
    claimExt(wb, data, '{78C0D931-6437-407D-A8EE-F0AAD7539E65}')
    expect([...wb.preserved!.parts.keys()].filter((n) => /pivot|slicer/.test(n))).toEqual([])
    // SmartArt is an object of the sheet: it goes when it is deleted.
    obj.deleteObjects(wb, data, wb.getSheet(data)!.props.shapes!.filter((s) => s.other?.what === 'SmartArt').map((s) => s.id))
    const p = await saved(wb)
    expect(p.names(/pivot|slicer|diagram/)).toEqual([])
    for (const s of ['customProperties', 'slicerList', `id="${X14_RULE}"`]) expect(p.sheet('Data')).not.toContain(s)
    expect(p.text.get('xl/workbook.xml')).not.toMatch(/customWorkbookViews|pivotCaches|slicerCache /)
    expect(drawingOf(p, 'Data')).toContain('name="Text Box 1"')
  })
})
