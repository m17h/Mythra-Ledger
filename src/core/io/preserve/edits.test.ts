import { describe, expect, it } from 'vitest'
import { importXlsx } from '..'
import { importXlsxFast } from '../fastImport'
import { exportLeanPackage } from '../save/prepare'
import { THEME1_XML } from '../save/theme1'
import { createEngine } from '../../engine'
import * as cmd from '../../commands'
import * as obj from '../../commands/objects'
import { Workbook } from '../../model/workbook'
import { parseRange } from '../../model/address'
import { everythingFile, Package, THREAD, VBA_BYTES, X14_RULE, zipFiles, type FixtureOptions } from './fixture'
import { claimDrawingObjects, claimElement, claimExt, claimPart, keptParts, keptText, lossText, saveLosses } from '.'

const concat = (d: Uint8Array | Uint8Array[]) => { const l = Array.isArray(d) ? d : [d]; const out = new Uint8Array(l.reduce((n, x) => n + x.length, 0)); let at = 0; for (const x of l) { out.set(x, at); at += x.length } return out }
const bytesOf = async (wb: Workbook, format?: 'xlsx' | 'xlsm') => zipFiles(Object.fromEntries((await exportLeanPackage(wb, undefined, format)).map((p) => [p.name, concat(p.data)])))
const open = async (opts: FixtureOptions = {}) => {
  const wb = await importXlsxFast(await everythingFile(THEME1_XML, opts))
  createEngine(wb)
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

  it('writes an edited chart from the model and says what that costs', async () => {
    const wb = await open(), s = wb.getSheetByName('Data')!
    obj.updateChart(wb, s.id, s.props.charts[0].id, { title: 'New title' })
    const losses = await saveLosses(wb)
    expect(losses).toHaveLength(1)
    expect(lossText(losses[0])).toBe('Details of charts you changed here: trendlines, error bars, axis scale (on “Data”)')
    const p = await saved(wb)
    expect(drawingOf(p, 'Data')).toContain('name="Back Shape"')
    wb.undo()
    expect(await saveLosses(wb)).toEqual([])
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
    // One step forward passes the next object the grid shows (the chart), staying below the text box.
    expect((await order()).slice(0, 4)).toEqual(['Sales Chart', 'Back Shape', 'Logo', 'Text Box 1'])
    obj.addImage(wb, s.id, { src: s.props.images[0].src, anchor: s.props.images[0].anchor })
    expect((await order()).at(-1)).toMatch(/^Picture/)
  })

  it('keeps the value of formulas that refer to other workbooks', async () => {
    const wb = await open()
    wb.engine!.recalculate(true)
    expect(wb.getSheetByName('Data')!.getCell(6, 2)?.value).toBe(43)
  })

  it('turns an edited thread note into a plain note, and says so', async () => {
    const wb = await open(), s = wb.getSheetByName('Data')!
    const note = s.comments.get([...s.comments.keys()].find((k) => s.comments.get(k)!.author?.startsWith('tc='))!)!
    wb.transact('note', () => wb.setComment(s.id, 3, 2, { ...note, text: 'something else' }))
    expect((await saveLosses(wb)).map((l) => l.kind)).toEqual(['thread'])
    expect((await saved(wb)).names(/threadedComments\/[^/]+\.xml$/)).toEqual([])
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

describe('claiming preserved content', { timeout: 60_000 }, () => {
  it('stops writing what the model has taken over', async () => {
    const wb = await open(), report = id(wb, 'Report'), data = id(wb, 'Data')
    const [pivot] = keptParts(wb, report, 'pivotTable')
    expect(await keptText(wb, pivot)).toContain('name="PivotTable1"')
    claimPart(wb, pivot)
    claimPart(wb, keptParts(wb, null, 'pivotCacheDefinition')[0])
    claimPart(wb, keptParts(wb, null, 'slicerCache')[0])
    claimPart(wb, keptParts(wb, data, 'slicer')[0])
    expect(claimDrawingObjects(wb, data, (a) => a.label === 'slicer' || a.label === 'SmartArt graphic').map((a) => a.z)).toEqual([4, 5])
    claimElement(wb, data, 'protectedRanges')
    claimElement(wb, null, 'workbookProtection')
    claimExt(wb, data, '{78C0D931-6437-407D-A8EE-F0AAD7539E65}')
    expect([...wb.preserved!.parts.keys()].filter((n) => /pivot|slicer|diagram/.test(n))).toEqual([])
    const p = await saved(wb)
    expect(p.names(/pivot|slicer|diagram/)).toEqual([])
    for (const s of ['protectedRange', 'slicerList', `id="${X14_RULE}"`]) expect(p.sheet('Data')).not.toContain(s)
    expect(p.text.get('xl/workbook.xml')).not.toMatch(/workbookProtection|pivotCaches|slicerCache /)
    expect(drawingOf(p, 'Data')).toContain('name="Text Box 1"')
  })
})
