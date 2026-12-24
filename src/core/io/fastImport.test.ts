/**
 * Differential validation of the fast importer against the classic (ExcelJS) importer on a corpus
 * of Cellar-authored, ExcelJS-authored and hand-written packages, plus direct checks for the cases
 * where the classic importer is known to be wrong (rows/cells without r, t="d", rPh in inline
 * strings, notes on cells absent from <sheetData>).
 */
import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import ExcelJS from 'exceljs/dist/exceljs.min.js'
import { Workbook } from '../model/workbook'
import * as cmd from '../commands'
import { createEngine } from '../engine'
import { cachedValuesTrusted, exportXlsx, importXlsx } from './xlsx'
import { exportLimits } from './sheetWriter'
import { importXlsxFast } from './fastImport'
import { workbookSnapshot } from './fast/snapshot'

const snapshot = workbookSnapshot

async function both(bytes: Uint8Array) {
  const classic = await importXlsx(bytes)
  let firstScreen = 0
  const fast = await importXlsxFast(bytes, { onFirstScreen: () => firstScreen++ })
  expect(firstScreen).toBe(1)
  return { classic, fast }
}

function featureWorkbook(): Workbook {
  const wb = new Workbook()
  createEngine(wb)
  cmd.addSheet(wb, 'My Data')
  const s = wb.sheets[0], d = wb.sheets[1]
  cmd.setRangeInputs(wb, s.id, { row: 0, col: 0 }, [[1, 2, 3, 'text', 'TRUE'], [4.5, -2, '=A1+B1', '=SUM(A1:C1)', '="x"&D1']])
  cmd.setCellInput(wb, s.id, 2, 0, '1/5/2024')
  cmd.setCellInput(wb, s.id, 3, 0, '12:30 PM')
  cmd.setCellInput(wb, s.id, 4, 0, '=""')
  cmd.setCellInput(wb, s.id, 5, 0, '=1/0')
  cmd.setCellInput(wb, s.id, 6, 0, '=XLOOKUP(2,A1:C1,A1:C1)')
  cmd.setCellInput(wb, s.id, 7, 0, '=SEQUENCE(3)')
  cmd.setCellInput(wb, s.id, 8, 3, "='My Data'!A1*2")
  cmd.setCellInput(wb, s.id, 9, 0, '$1,234.50')
  cmd.setCellInput(wb, s.id, 10, 0, '  spaced  ')
  cmd.setCellInput(wb, s.id, 11, 0, 'a & b < c > "d"')
  cmd.setCellInput(wb, d.id, 0, 0, '5')
  wb.transact('style', () => {
    const bold = wb.styles.intern({ font: { bold: true, color: '#FF0000' }, fill: { color: '#FFFF00', pattern: 'solid' }, border: { top: { style: 'thin', color: '#000000' } } })
    wb.setCellStyleId(s.id, 0, 0, bold)
    wb.setCell(s.id, 20, 5, { value: null, styleId: bold })
    wb.setRowHeight(s.id, 3, 40)
    wb.setRowHidden(s.id, 12, true)
    wb.setColWidth(s.id, 2, 120)
    wb.setColHidden(s.id, 6, true)
    wb.setRowStyle(s.id, 15, bold)
    wb.setComment(s.id, 1, 1, { text: 'A note' })
    wb.setHyperlink(s.id, 0, 3, { target: 'https://example.com', tooltip: 'tip' })
    wb.setHyperlink(s.id, 1, 3, { target: "#'My Data'!A1" })
    wb.setSheetProp(s.id, 'merges', [{ start: { row: 14, col: 0 }, end: { row: 14, col: 2 } }])
    wb.setSheetProp(s.id, 'freeze', { rows: 1, cols: 1 })
    wb.setSheetProp(s.id, 'rowGroups', [{ start: 16, end: 18, level: 1, collapsed: false }])
  })
  cmd.setCellInput(wb, s.id, 14, 0, 'merged')
  return wb
}

async function excelJsWorkbook(date1904 = false): Promise<Uint8Array> {
  const x: any = new ExcelJS.Workbook()
  x.properties.date1904 = date1904
  const ws = x.addWorksheet('Data')
  ws.getCell('A1').value = 'Header'
  ws.getCell('B1').value = { richText: [{ text: 'Rich ', font: { bold: true } }, { text: 'text' }] }
  ws.getCell('A2').value = 10
  ws.getCell('A3').value = 20
  ws.getCell('A4').value = 30
  ws.getCell('B2').value = { formula: 'A2*2', result: 20, shareType: 'shared', ref: 'B2:B4' }
  ws.getCell('B3').value = { sharedFormula: 'B2', result: 40 }
  ws.getCell('B4').value = { sharedFormula: 'B2', result: 60 }
  ws.getCell('C2').value = { formula: 'SUM(A2:A4)', result: 60, shareType: 'array', ref: 'C2:C2' }
  ws.getCell('D2').value = new Date(Date.UTC(2024, 0, 15))
  ws.getCell('D2').numFmt = 'yyyy-mm-dd'
  ws.getCell('D3').value = { formula: 'D2+1', result: new Date(Date.UTC(2024, 0, 16)) }
  ws.getCell('D3').numFmt = 'yyyy-mm-dd'
  ws.getCell('E2').value = true
  ws.getCell('E3').value = { error: '#N/A' }
  ws.getCell('E4').value = { formula: 'NA()', result: { error: '#N/A' } }
  ws.getCell('F2').value = { text: 'link', hyperlink: 'https://example.org' }
  ws.getCell('F3').value = 3.14159
  ws.getCell('F3').numFmt = '0.00%'
  ws.getCell('F3').font = { italic: true, name: 'Arial', size: 14 }
  ws.getCell('F3').alignment = { horizontal: 'center', wrapText: true }
  ws.getCell('G2').value = 'noted'
  ws.getCell('G2').note = 'Plain note'
  ws.mergeCells('A6:C7')
  ws.getCell('A6').value = 'merged area'
  ws.getRow(9).height = 30
  ws.getRow(10).hidden = true
  ws.getRow(11).outlineLevel = 1
  ws.getColumn(3).width = 25
  ws.getCell('H1').value = { formula: 'A1&"!"', result: 'Header!' }
  for (let r = 20; r < 300; r++) { ws.getCell(r, 1).value = r; ws.getCell(r, 2).value = `s${r % 7}`; ws.getCell(r, 3).value = { formula: `A${r}*3`, result: r * 3 } }
  const ws2 = x.addWorksheet('Hidden', { state: 'hidden' })
  ws2.getCell('A1').value = 'h'
  x.addWorksheet('Empty')
  return new Uint8Array(await x.xlsx.writeBuffer())
}

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
/** Minimal hand-written package around one sheet XML. */
async function rawPackage(sheetData: string, opts: { prefix?: string; date1904?: boolean; extra?: Record<string, string>; sheetRels?: string; sst?: string; sheetTail?: string } = {}): Promise<Uint8Array> {
  const p = opts.prefix ? `${opts.prefix}:` : ''
  const ns = opts.prefix ? `xmlns:${opts.prefix}="${MAIN}"` : `xmlns="${MAIN}"`
  const zip = new JSZip()
  zip.file('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>')
  zip.file('_rels/.rels', '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>')
  zip.file('xl/workbook.xml', `<?xml version="1.0" encoding="UTF-8"?><${p}workbook ${ns} xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">${opts.date1904 ? `<${p}workbookPr date1904="1"/>` : ''}<${p}sheets><${p}sheet name="S" sheetId="1" r:id="rId1"/></${p}sheets></${p}workbook>`)
  zip.file('xl/_rels/workbook.xml.rels', `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>${opts.sst ? '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>' : ''}</Relationships>`)
  zip.file('xl/styles.xml', `<?xml version="1.0" encoding="UTF-8"?><styleSheet xmlns="${MAIN}"><numFmts count="1"><numFmt numFmtId="164" formatCode="yyyy-mm-dd"/></numFmts><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="3"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/><xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs></styleSheet>`)
  if (opts.sst) zip.file('xl/sharedStrings.xml', `<?xml version="1.0" encoding="UTF-8"?><sst xmlns="${MAIN}">${opts.sst}</sst>`)
  zip.file('xl/worksheets/sheet1.xml', `<?xml version="1.0" encoding="UTF-8"?><${p}worksheet ${ns} xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><${p}sheetData>${sheetData}</${p}sheetData>${opts.sheetTail ?? ''}</${p}worksheet>`)
  if (opts.sheetRels) zip.file('xl/worksheets/_rels/sheet1.xml.rels', opts.sheetRels)
  for (const [k, v] of Object.entries(opts.extra ?? {})) zip.file(k, v)
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' })
}

describe('fast importer: differential vs classic importer', () => {
  it('Cellar-authored workbook with every feature', async () => {
    const { classic, fast } = await both(await exportXlsx(featureWorkbook()))
    expect(snapshot(fast)).toEqual(snapshot(classic))
  })

  it('Cellar-authored big sheet (streaming writer path)', async () => {
    const wb = featureWorkbook()
    const s = wb.sheets[0]
    wb.withoutHistory(() => {
      for (let r = 30; r < 3000; r++) { wb.setCell(s.id, r, 0, { value: r }); wb.setCell(s.id, r, 1, { value: `row ${r}` }); wb.setCell(s.id, r, 2, { value: r * 2, formula: `A${r + 1}*2` }) }
    })
    const prev = exportLimits.largeSheetCells
    exportLimits.largeSheetCells = 100
    try {
      const { classic, fast } = await both(await exportXlsx(wb))
      expect(snapshot(fast)).toEqual(snapshot(classic))
    } finally { exportLimits.largeSheetCells = prev }
  })

  it('ExcelJS-authored workbook (shared strings, rich text, shared/array formulas, dates, merges, notes, links)', async () => {
    const { classic, fast } = await both(await excelJsWorkbook())
    expect(snapshot(fast)).toEqual(snapshot(classic))
    expect(fast.sheets[0].getCell(2, 1)?.formula).toBe('A3*2')
  })

  it('1904 date system', async () => {
    const { classic, fast } = await both(await excelJsWorkbook(true))
    expect(snapshot(fast)).toEqual(snapshot(classic))
  })

  it('hand-written: shared formulas across blocks, errors, booleans, inline strings', async () => {
    let rows = ''
    for (let r = 1; r <= 200; r++) rows += `<row r="${r}"><c r="A${r}"><v>${r}</v></c><c r="B${r}">${r === 1 ? '<f t="shared" ref="B1:B200" si="0">A1+$A$1</f>' : '<f t="shared" si="0"/>'}<v>${r + 1}</v></c><c r="C${r}" t="b"><v>${r % 2}</v></c><c r="D${r}" t="e"><v>#DIV/0!</v></c><c r="E${r}" t="inlineStr"><is><t>in ${r}</t></is></c><c r="F${r}" s="1" t="s"><v>${r % 2}</v></c></row>`
    const bytes = await rawPackage(rows, { sst: '<si><t>zero</t></si><si><r><t>o</t></r><r><rPr><b/></rPr><t>ne</t></r><rPh><t>PH</t></rPh></si>' })
    const { classic, fast } = await both(bytes)
    expect(snapshot(fast)).toEqual(snapshot(classic))
    expect(fast.sheets[0].getCell(150, 1)?.formula).toBe('A151+$A$1')
    expect(fast.sheets[0].getValue(0, 5)).toBe('one')
  })

  it('hand-written: namespace prefixes (x:c)', async () => {
    const data = '<x:row r="1"><x:c r="A1"><x:v>1</x:v></x:c><x:c r="B1" t="inlineStr"><x:is><x:t>p</x:t></x:is></x:c><x:c r="C1"><x:f>A1*2</x:f><x:v>2</x:v></x:c></x:row>'
    const bytes = await rawPackage(data, { prefix: 'x' })
    const fast = await importXlsxFast(bytes)
    const s = fast.sheets[0]
    expect(s.getValue(0, 0)).toBe(1)
    expect(s.getValue(0, 1)).toBe('p')
    expect(s.getCell(0, 2)).toMatchObject({ formula: 'A1*2', value: 2 })
  })
})

describe('trusting cached values on open', () => {
  it('trusts Cellar files, and other files only without fullCalcOnLoad or uncached formulas', async () => {
    const cellar = await exportXlsx(featureWorkbook())
    expect(cachedValuesTrusted(await importXlsxFast(cellar))).toBe(true)
    expect(cachedValuesTrusted(await importXlsx(cellar))).toBe(true)
    const cached = await rawPackage('<row r="1"><c r="A1"><v>2</v></c><c r="B1"><f>A1*2</f><v>4</v></c></row>')
    expect(cachedValuesTrusted(await importXlsxFast(cached))).toBe(true)
    const uncached = await rawPackage('<row r="1"><c r="A1"><v>2</v></c><c r="B1"><f>A1*2</f></c></row>')
    expect(cachedValuesTrusted(await importXlsxFast(uncached))).toBe(false)
    expect(cachedValuesTrusted(await importXlsx(uncached))).toBe(false)
  })
})

it('both importers read the results 0, FALSE, "" and errors of formulas', async () => {
  const file = await rawPackage('<row r="1"><c r="A1"><f>B9</f><v>0</v></c><c r="B1" t="b"><f>1=2</f><v>0</v></c><c r="C1" t="str"><f>""</f><v></v></c><c r="D1" t="e"><f>1/0</f><v>#DIV/0!</v></c><c r="E1"><f>B9*2</f></c><c r="F1"><f t="shared" ref="F1:G1" si="0">H9*2</f><v>0</v></c><c r="G1"><f t="shared" si="0"/><v>0</v></c><c r="H1"><f t="array" ref="H1">SUM(B9:C9*2)</f><v>0</v></c></row>')
  const { classic, fast } = await both(file)
  for (const wb of [classic, fast]) expect([0, 1, 2, 3, 4, 5, 6, 7].map((c) => wb.sheets[0].getValue(0, c))).toEqual([0, false, '', { type: 'error', code: '#DIV/0!' }, null, 0, 0, 0])
})

describe('fast importer: cases the classic importer gets wrong', () => {
  for (const empty of [false, true]) it(`shows the selected ${empty ? 'empty' : 'populated'} sheet before an earlier unselected sheet`, async () => {
    const base = await rawPackage('<row r="1"><c r="A1"><v>100</v></c></row>')
    const zip = await JSZip.loadAsync(base)
    zip.file('xl/workbook.xml', `<workbook xmlns="${MAIN}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><bookViews><workbookView activeTab="1"/></bookViews><sheets><sheet name="S" sheetId="1" r:id="rId1"/><sheet name="Selected" sheetId="2" r:id="rIdSelected"/></sheets></workbook>`)
    zip.file('xl/_rels/workbook.xml.rels', (await zip.file('xl/_rels/workbook.xml.rels')!.async('string')).replace('</Relationships>', '<Relationship Id="rIdSelected" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/></Relationships>'))
    zip.file('xl/worksheets/sheet2.xml', `<worksheet xmlns="${MAIN}"><sheetData>${empty ? '' : '<row r="1"><c r="A1"><v>2</v></c></row>'}</sheetData></worksheet>`)
    let first: { names: string[]; value: unknown } | undefined
    const result = await importXlsxFast(await zip.generateAsync({ type: 'uint8array' }), { onFirstScreen: wb => { first = { names: wb.sheets.map(s => s.name), value: wb.sheets[0].getValue(0, 0) } } })
    expect(first).toEqual({ names: ['Selected'], value: empty ? null : 2 })
    expect(result.sheets.map(s => s.name)).toEqual(['S', 'Selected'])
  })

  it('cancels a silent legacy runner with a mutable abort flag', async () => {
    const signal = { aborted: false }
    let stopped = false
    const work = importXlsxFast(new Uint8Array(), { signal, scan: () => ({ cancel() { stopped = true } }) })
    signal.aborted = true
    await expect(work).rejects.toThrow('cancelled')
    expect(stopped).toBe(true)
  })
  it('rows and cells without r, t="d" dates, rPh in inline strings, decoded entities', async () => {
    const data = '<row><c><v>1</v></c><c><v>2</v></c><c r="E1"><v>5</v></c><c><v>6</v></c></row><row><c t="d" s="2"><v>2024-01-15T00:00:00</v></c><c t="inlineStr"><is><t>base</t><rPh sb="0" eb="1"><t>PHON</t></rPh></is></c><c t="str"><f>"&amp;lt;"</f><v>&amp;lt;</v></c></row>'
    const fast = await importXlsxFast(await rawPackage(data))
    const s = fast.sheets[0]
    expect([s.getValue(0, 0), s.getValue(0, 1), s.getValue(0, 4), s.getValue(0, 5)]).toEqual([1, 2, 5, 6])
    expect(s.getValue(1, 0)).toBe(45306)
    expect(s.getValue(1, 1)).toBe('base')
    expect(s.getValue(1, 2)).toBe('&lt;')
  })

  it('notes on cells that are not in <sheetData> are kept, with their author', async () => {
    const comments = `<?xml version="1.0" encoding="UTF-8"?><comments xmlns="${MAIN}"><authors><author>Ann</author></authors><commentList><comment ref="C3" authorId="0"><text><r><t>Hello</t></r></text></comment></commentList></comments>`
    const rels = '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments1.xml"/></Relationships>'
    const fast = await importXlsxFast(await rawPackage('<row r="1"><c r="A1"><v>1</v></c></row>', { sheetRels: rels, extra: { 'xl/comments1.xml': comments } }))
    expect([...fast.sheets[0].comments.values()]).toEqual([{ text: 'Hello', author: 'Ann' }])
  })

  it('cancels', async () => {
    const signal = { aborted: false }
    const p = importXlsxFast(await excelJsWorkbook(), { signal, onFirstScreen: () => { signal.aborted = true } })
    await expect(p).rejects.toThrow('cancelled')
  })
})
