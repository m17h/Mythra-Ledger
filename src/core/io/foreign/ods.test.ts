/** Reading .ods files as LibreOffice writes them (Excel's own are in foreign.test.ts). */
import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { formatRange } from '../../model/address'
import { importXlsx } from '../xlsx'
import { odsToPackage } from './ods'
import { duration, serial } from './odsTime'
import { address, fromOpen, rectOf, toOpen } from './openFormula'

const NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="t" xmlns:text="x" xmlns:style="s" xmlns:fo="f" xmlns:number="n" xmlns:xlink="l" xmlns:dc="d" xmlns:draw="w" xmlns:calcext="c" xmlns:loext="o" xmlns:config="g"'
async function ods(body: string, styles = '', o: { settings?: string; common?: string; manifest?: string; generator?: string; master?: string } = {}): Promise<Uint8Array> {
  const zip = new JSZip()
  zip.file('mimetype', 'application/vnd.oasis.opendocument.spreadsheet')
  zip.file('META-INF/manifest.xml', o.manifest ?? '<manifest:manifest/>')
  zip.file('meta.xml', `<office:document-meta><office:meta><meta:generator>${o.generator ?? 'LibreOffice/24.2'}</meta:generator><dc:title>A &amp; B</dc:title></office:meta></office:document-meta>`)
  zip.file('styles.xml', `<office:document-styles ${NS}><office:styles><style:default-style style:family="table-cell"><style:text-properties style:font-name="Liberation Sans" fo:font-size="10pt"/></style:default-style><style:style style:name="Default" style:family="table-cell"/>${o.common ?? ''}</office:styles>${o.master ?? ''}</office:document-styles>`)
  zip.file('content.xml', `<?xml version="1.0"?>\n<office:document-content ${NS}><office:font-face-decls><style:font-face style:name="Liberation Sans" svg:font-family="&apos;Liberation Sans&apos;"/></office:font-face-decls><office:automatic-styles>${styles}</office:automatic-styles><office:body><office:spreadsheet>${body}</office:spreadsheet></office:body></office:document-content>`)
  if (o.settings) zip.file('settings.xml', `<office:document-settings ${NS}><office:settings>${o.settings}</office:settings></office:document-settings>`)
  return zip.generateAsync({ type: 'uint8array' })
}
async function read(...a: Parameters<typeof ods>) {
  const book = await odsToPackage(await ods(...a))
  return { wb: await importXlsx(await book.package()), lost: book.lost.list(), calc: book.calc }
}
const num = (v: number, more = ''): string => `<table:table-cell office:value-type="float" office:value="${v}" calcext:value-type="float"${more}><text:p>${v}</text:p></table:table-cell>`
const str = (v: string, more = ''): string => `<table:table-cell office:value-type="string" calcext:value-type="string"${more}><text:p>${v}</text:p></table:table-cell>`
const table = (rows: string, name = 'Sheet1', more = ''): string => `<table:table table:name="${name}"${more}>${rows}</table:table>`
const row = (cells: string, more = ''): string => `<table:table-row${more}>${cells}</table:table-row>`

describe('OpenFormula', () => {
  it.each([
    ['of:=SUM([.A1:.B3];[$Sheet2.$C$1])', 'SUM(A1:B3,Sheet2!$C$1)'],
    ["of:=[$'It''s a [test]'.A1]+1", "'It''s a [test]'!A1+1"],
    ['of:={1;2|3;4}', '{1,2;3,4}'],
    ['of:=SUM([.A1]~[.B2]!([.B1:.B3]))', 'SUM((A1,B2 (B1:B3)))'],
    ['of:=COM.MICROSOFT.CONCAT("a;b";[.A1:.A1048576])', '_xlfn.CONCAT("a;b",A:A)'],
    ['of:=SUM([.A1:.XFD1])+SUM([.$2:.$3])', 'SUM(1:1)+SUM($2:$3)'],
    ['of:=LEGACY.NORMSDIST(1)+CHISQDIST(1;2;TRUE())', 'NORMSDIST(1)+_xlfn.CHISQ.DIST(1,2,TRUE())'],
    ['of:=CEILING([.A1];2;1)', '_xlfn.CEILING.MATH(A1,2,1)'],
    ['of:=SUM([Sheet1.A1:Sheet3.B2])', 'SUM(Sheet1:Sheet3!A1:B2)'],
    ['of:=IF([.A1]<>"";-[.B1]%;)', 'IF(A1<>"",-B1%,)'],
    ['of:=[.#REF!]+[$Sheet1.#REF!]', '#REF!+Sheet1!#REF!'],
    ['of:=$$Rate*[.A1]^2', 'Rate*A1^2'],
    ['msoxl:=SUM(A1,B2)', 'SUM(A1,B2)'],
    ['of:=COM.MICROSOFT.SINGLE(INDEX([.A1:.A3];2))', 'INDEX(A1:A3,2)']
  ])('%s', (open, excel) => { expect(fromOpen(open)).toBe(excel) })
  it.each(["of:=['file:///C:/a.ods'#$Sheet1.A1]", 'of:=ORG.OPENOFFICE.EASTERSUNDAY(2024)', 'of:=SUM([.A1)', 'of:=((1)', 'grid:=1', 'of:=', "of:='Label'", `of:=${'('.repeat(300)}1${')'.repeat(300)}`])('refuses %.60s', (open) => { expect(() => fromOpen(open)).toThrow() })
  it('moves relative references', () => {
    expect(fromOpen('of:=[.$B3]+[.C$4]+[$Sheet1.D5]', undefined, { row: -2, col: 1 })).toBe('$B1+D$4+Sheet1!E3')
  })
  it('writes what it reads', () => {
    for (const f of ['SUM(A1:B3,Sheet2!$C$1)', "'It''s'!A1&\"a;b\"", '{1,2;3,4}', 'SUM((A1,B2))', 'IF(A1<>"",-B1%,)', 'SUM($A:$C)', 'XLOOKUP(1,A1:A3,B1:B3)', 'CHIDIST(1,2)', 'Rate*2', 'SUM(Sheet1:Sheet3!A1:B2)', 'A1:A3 A2:C2', 'IF(TRUE(),1,2)']) {
      const open = toOpen(f)!
      expect([open, fromOpen(open).replace(/_xlfn\./g, '').replace(/^SUM\(A:C\)$/, 'SUM($A:$C)')]).toEqual([open, f])
    }
    expect([toOpen('Sales[Sum]*2'), toOpen('A1#'), toOpen("'[1]Sheet1'!A1")]).toEqual([undefined, undefined, undefined])
  })
  it('reads addresses, dates and times', () => {
    expect(rectOf(address("$'a.b'.B2:$'a.b'.C5"))).toEqual({ r1: 1, r2: 4, c1: 1, c2: 2 })
    expect([serial('2024-02-29', false), serial('1900-01-01', false), serial('1900-03-01T12:00:00', false), serial('2024-02-29', true), serial('x', false)]).toEqual([45351, 1, 61.5, 43889, undefined])
    expect([duration('PT12H00M00S'), duration('PT36H'), duration('-PT06H'), duration('soon')]).toEqual([0.5, 1.5, -0.25, undefined])
  })
})

describe('LibreOffice files', () => {
  it('values, repeated cells and rows, formulas, errors', async () => {
    const { wb, lost, calc } = await read(table(
      row(num(1) + str('a  b<text:s text:c="2"/>c') + `<table:table-cell office:value-type="boolean" office:boolean-value="true"/>` + num(7, ' table:number-columns-repeated="3"')) +
      row(num(2, ' table:formula="of:=[.A1]*2"') + `<table:table-cell table:formula="of:=1/0" office:value-type="string" office:string-value="" calcext:value-type="error"><text:p>#DIV/0!</text:p></table:table-cell>` + `<table:table-cell office:value-type="date" office:date-value="2024-02-29"/><table:table-cell office:value-type="time" office:time-value="PT06H00M00S"/>`, ' table:number-rows-repeated="2"') +
      row('<table:table-cell table:number-columns-repeated="16384"/>', ' table:number-rows-repeated="1048570"') +
      row(num(9, ` table:formula="of:=['file:///x.ods'#Sheet1.A1]"`))
    ))
    const s = wb.sheets[0], values = [0, 1, 2].map((r) => [0, 1, 2, 3, 4, 5].map((c) => { const v = s.getValue(r, c); return v && typeof v === 'object' ? (v as { code: string }).code : v }))
    expect(values).toEqual([[1, 'a b  c', true, 7, 7, 7], [2, '#DIV/0!', 45351, 0.25, null, null], [2, '#DIV/0!', 45351, 0.25, null, null]])
    expect([s.getCell(1, 0)?.formula, s.getCell(1, 1)?.formula, s.getValue(1048573, 0), s.getCell(1048573, 0)?.formula]).toEqual(['A1*2', '1/0', 9, undefined])
    expect([lost, calc.fullCalcOnLoad]).toEqual([['a formula with data of another program or file that could not be read (its value is there)'], undefined])
  })

  it('formulas to other workbooks, with the values copied from there', async () => {
    const file = "file:///C:/My%20files/it''s.xlsx", cell = (type: string, more: string, text = '') => `<table:table-cell office:value-type="${type}" ${more}><text:p>${text}</text:p></table:table-cell>`
    const { wb, lost } = await read(
      table(row(num(22, ` table:formula="of:=['${file}'#$Data.A1]*2"`) + num(16, ` table:formula="of:=SUM(['${file}'#$'My sheet'.$A$1:.B2])"`) + num(9, ` table:formula="of:=['file:///never.ods'#$Data.A1]"`) + num(8, ` table:formula="of:=['${file}'#$Gone.A1]"`))) +
      table(row(num(11) + str('x', ' table:number-columns-repeated="2"')) + row(cell('boolean', 'office:boolean-value="false"') + cell('string', 'calcext:value-type="error"', '#N/A'), ' table:number-rows-repeated="2"') + row('<table:table-cell table:number-columns-repeated="16384"/>', ' table:number-rows-repeated="1048573"'), `'${file}'#Data`) +
      table('<table:table-source xlink:href="x"/><table:table-column/>' + row(num(4, ' table:number-columns-repeated="2"'), ' table:number-rows-repeated="2"'), `'${file}'#My sheet`)
    )
    const s = wb.sheets[0], na = { type: 'error', code: '#N/A' }
    expect(wb.sheets.length).toBe(1)
    expect([0, 1, 2, 3].map((c) => [s.getCell(0, c)?.formula, s.getValue(0, c)])).toEqual([["'[1]Data'!A1*2", 22], ["SUM('[1]My sheet'!$A$1:B2)", 16], [undefined, 9], [undefined, 8]])
    expect(wb.links).toEqual([{ path: "C:\\My files\\it's.xlsx", names: [], sheets: [{ name: 'Data', cells: { rows: [0, 0, 0, 1, 1, 2, 2], cols: [0, 1, 2, 0, 1, 0, 1], values: [11, 'x', 'x', false, na, false, na] } }, { name: 'My sheet', cells: { rows: [0, 0, 1, 1], cols: [0, 1, 0, 1], values: [4, 4, 4, 4] } }] }])
    expect(lost).toEqual(['2 formulas with data of other programs or files that could not be read (their values are there)'])
  })

  it('formats: inheritance, borders, alignment, number styles, named styles, row and column formats', async () => {
    const styles = `<number:date-style style:name="N84"><number:year number:style="long"/><number:text>-</number:text><number:month number:style="long"/><number:text>-</number:text><number:day number:style="long"/></number:date-style>
      <number:percentage-style style:name="N11"><number:number number:decimal-places="2" number:min-integer-digits="1"/><number:text>%</number:text></number:percentage-style>
      <number:currency-style style:name="N5P0" style:volatile="true"><number:number number:decimal-places="2" number:min-integer-digits="1" number:grouping="true"/><number:text> </number:text><number:currency-symbol number:language="de" number:country="DE">€</number:currency-symbol></number:currency-style>
      <number:currency-style style:name="N5"><style:text-properties fo:color="#ff0000"/><number:text>-</number:text><number:number number:decimal-places="2" number:min-integer-digits="1" number:grouping="true"/><number:text> </number:text><number:currency-symbol number:language="de" number:country="DE">€</number:currency-symbol><style:map style:condition="value()&gt;=0" style:apply-style-name="N5P0"/></number:currency-style>
      <number:time-style style:name="N9" number:truncate-on-overflow="false"><number:hours number:style="long"/><number:text>:</number:text><number:minutes number:style="long"/></number:time-style>
      <style:style style:name="ce1" style:family="table-cell" style:parent-style-name="Heading_20_X" style:data-style-name="N84"><style:table-cell-properties fo:border="0.75pt solid #0000ff" fo:border-bottom="2.49pt solid #00ff00" style:vertical-align="middle" fo:wrap-option="wrap"/><style:paragraph-properties fo:text-align="end" fo:margin-left="0cm"/></style:style>
      <style:style style:name="ce2" style:family="table-cell" style:parent-style-name="Default" style:data-style-name="N11"/><style:style style:name="ce3" style:family="table-cell" style:parent-style-name="Default" style:data-style-name="N5"><style:table-cell-properties fo:background-color="#ffff00" style:rotation-angle="270"/></style:style><style:style style:name="ce4" style:family="table-cell" style:parent-style-name="Default" style:data-style-name="N9"/>
      <style:style style:name="co1" style:family="table-column"><style:table-column-properties style:column-width="2cm"/></style:style><style:style style:name="co2" style:family="table-column"><style:table-column-properties style:column-width="5cm"/></style:style>
      <style:style style:name="ro1" style:family="table-row"><style:table-row-properties style:row-height="20pt"/></style:style><style:style style:name="ro2" style:family="table-row"><style:table-row-properties style:row-height="12.8pt"/></style:style>
      <style:style style:name="T1" style:family="text"><style:text-properties fo:font-weight="bold"/></style:style>`
    const { wb } = await read(table(
      '<table:table-column table:style-name="co2" table:default-cell-style-name="ce2"/><table:table-column table:style-name="co1" table:default-cell-style-name="Default"/><table:table-column table:style-name="co1" table:visibility="collapse" table:default-cell-style-name="Default"/><table:table-column table:style-name="co1" table:number-columns-repeated="16381" table:default-cell-style-name="Default"/>' +
      row(num(1, ' table:style-name="ce1"') + num(2, ' table:style-name="ce3"') + num(3, ' table:style-name="ce4"') + str('one <text:span text:style-name="T1">two</text:span>'), ' table:style-name="ro1"') +
      row(num(0.5) + '<table:table-cell table:style-name="ce3"/>', ' table:style-name="ro2"') +
      row('<table:table-cell table:number-columns-repeated="16384"/>', ' table:style-name="ro2" table:number-rows-repeated="1048574"')
    ), styles, { common: '<style:style style:name="Heading_20_X" style:display-name="Heading X" style:family="table-cell" style:parent-style-name="Default"><style:text-properties fo:font-weight="bold" fo:font-size="150%"/></style:style>' })
    const s = wb.sheets[0], at = (r: number, c: number) => wb.styles.get(s.styleIdAt(r, c))
    expect(at(0, 0)).toMatchObject({ numberFormat: 'yyyy-mm-dd', font: { bold: true }, alignment: { horizontal: 'right', vertical: 'middle', wrapText: true }, border: { top: { style: 'thin', color: '#0000FF' }, bottom: { style: 'thick', color: '#00FF00' } } })
    expect([at(0, 1).numberFormat, at(0, 1).fill?.color, at(0, 2).numberFormat]).toEqual(['#,##0.00 [$€-407];[Red]-#,##0.00 [$€-407]', '#FFFF00', '[hh]:mm'])
    expect([at(1, 0).numberFormat, at(500, 0).numberFormat, at(1, 1).fill?.color, at(1, 3).fill]).toEqual(['0.00%', '0.00%', '#FFFF00', undefined])
    expect([s.colWidth(0), s.colWidth(1), s.colWidth(900), [...s.hiddenCols], Math.round(s.rowHeight(0) * 7.5) / 10, Math.round(s.rowHeight(5) * 7.5) / 10]).toEqual([189, 76, 76, [2], 20, 12.8])
    expect([wb.props.defaultFont.name, wb.props.defaultFont.size, wb.props.cellStyles?.map((c) => c.name)]).toEqual(['Liberation Sans', 10, ['Heading X']])
    expect(s.getCell(0, 3)?.value).toBe('one two')
  })

  it('merges, notes, links, names, print areas, filters, groups, frozen panes and pages', async () => {
    const { wb, lost } = await read(
      table('<table:table-header-rows>' + row('<table:table-cell office:value-type="string" table:number-columns-spanned="2" table:number-rows-spanned="2"><office:annotation><dc:creator>Someone</dc:creator><text:p>First</text:p><text:p>Second</text:p></office:annotation><text:p>Title</text:p></table:table-cell><table:covered-table-cell/>') + '</table:table-header-rows>' + row('<table:covered-table-cell table:number-columns-repeated="2"/>') +
        '<table:table-row-group table:display="false">' + row(str('<text:a xlink:href="https://example.com/?a=1&amp;b=2">Site</text:a>') + str('<text:a xlink:href="#Sheet%202.B3">There</text:a>'), ' table:visibility="collapse"') + '</table:table-row-group>' +
        '<table:named-expressions><table:named-range table:name="Local" table:base-cell-address="$Sheet1.$A$1" table:cell-range-address="$Sheet1.$A$1:.$B$2"/></table:named-expressions>', 'Sheet1', ' table:style-name="ta1" table:print-ranges="Sheet1.A1:Sheet1.C9"') +
      table(row(num(1)), 'Sheet 2') +
      '<table:named-expressions><table:named-expression table:name="Twice" table:base-cell-address="$Sheet1.$B$2" table:expression="of:=[.A2]*2"/></table:named-expressions>' +
      `<table:database-ranges><table:database-range table:name="__Anonymous_Sheet_DB__0" table:target-range-address="Sheet1.A3:Sheet1.C9" table:display-filter-buttons="true"><table:filter><table:filter-and><table:filter-condition table:field-number="0" table:value="5" table:operator="&gt;"/><table:filter-condition table:field-number="1" table:value="x" table:operator="="><table:filter-set-item table:value="x"/><table:filter-set-item table:value="y"/></table:filter-condition></table:filter-and></table:filter></table:database-range></table:database-ranges><table:data-pilot-tables><table:data-pilot-table/></table:data-pilot-tables>`,
      '<style:style style:name="ta1" style:family="table" style:master-page-name="mp1"><style:table-properties table:display="true" style:writing-mode="lr-tb" table:tab-color="#ff8000"/></style:style>',
      {
        master: '<office:automatic-styles><style:page-layout style:name="pm1"><style:page-layout-properties fo:page-width="29.7cm" fo:page-height="21.001cm" style:print-orientation="landscape" fo:margin-top="1cm" fo:margin-bottom="2cm" fo:margin-left="2cm" fo:margin-right="2cm" style:scale-to-X="1" style:scale-to-Y="0" style:print="grid headers"/><style:header-style><style:header-footer-properties fo:min-height="1cm"/></style:header-style><style:footer-style/></style:page-layout></office:automatic-styles><office:master-styles><style:master-page style:name="mp1" style:page-layout-name="pm1"><style:header><style:region-left><text:p>Left &amp; <text:sheet-name>???</text:sheet-name></text:p></style:region-left><style:region-right><text:p>Page <text:page-number>1</text:page-number></text:p></style:region-right></style:header><style:footer style:display="false"><text:p>no</text:p></style:footer></style:master-page></office:master-styles>',
        settings: '<config:config-item-set config:name="ooo:view-settings"><config:config-item-map-indexed config:name="Views"><config:config-item-map-entry><config:config-item-map-named config:name="Tables"><config:config-item-map-entry config:name="Sheet1"><config:config-item config:name="HorizontalSplitMode" config:type="short">2</config:config-item><config:config-item config:name="VerticalSplitMode" config:type="short">2</config:config-item><config:config-item config:name="HorizontalSplitPosition" config:type="int">1</config:config-item><config:config-item config:name="VerticalSplitPosition" config:type="int">2</config:config-item><config:config-item config:name="ShowGrid" config:type="boolean">false</config:config-item></config:config-item-map-entry></config:config-item-map-named><config:config-item config:name="ActiveTable" config:type="string">Sheet 2</config:config-item></config:config-item-map-entry></config:config-item-map-indexed></config:config-item-set>'
      })
    const s = wb.sheets[0], p = s.props
    expect(p.merges.map(formatRange)).toEqual(['A1:B2'])
    expect([...s.comments.values()].map((c) => [c.text, c.author])).toEqual([['First\nSecond', 'Someone']])
    expect([...s.hyperlinks.values()].map((h) => h.target)).toEqual(['https://example.com/?a=1&b=2', "#'Sheet 2'!B3"])
    expect(wb.names.map((n) => [n.name, n.formula, n.scopeSheetId === s.id])).toEqual([['Local', 'Sheet1!$A$1:$B$2', true], ['Twice', 'XFD1*2', false]])
    expect([p.freeze, p.showGridlines, p.tabColor, [...s.hiddenRows]]).toEqual([{ rows: 2, cols: 1 }, false, '#FF8000', [2]])
    expect([p.autoFilter && formatRange(p.autoFilter.range), p.autoFilter?.columns[1]]).toEqual(['A3:C9', { values: ['x', 'y'] }])
    expect(p.print).toMatchObject({ orientation: 'landscape', printTitlesRows: [0, 0], header: '&LLeft && &A&RPage &P' })
    expect([p.print?.margins?.top.toFixed(2), p.print?.margins?.header.toFixed(2), p.print?.footer]).toEqual(['0.79', '0.39', undefined])
    expect(lost).toEqual(['a PivotTable (its cells are there)'])
  })

  it('validation and conditional formats, as LibreOffice and as the standard writes them', async () => {
    const common = '<style:style style:name="Good" style:family="table-cell" style:parent-style-name="Default"><style:text-properties fo:color="#006600"/><style:table-cell-properties fo:background-color="#ccffcc"/></style:style>'
    const { wb, lost } = await read(
      '<table:content-validations><table:content-validation table:name="val1" table:condition="of:cell-content-is-in-list([$Sheet1.$C$1:.$C$3])" table:allow-empty-cell="false" table:base-cell-address="Sheet1.A1"><table:error-message table:message-type="information" table:display="true" table:title="No"><text:p>Pick one</text:p></table:error-message></table:content-validation><table:content-validation table:name="val2" table:condition="of:cell-content-text-length()&lt;=[.B1]" table:base-cell-address="Sheet1.A2"/></table:content-validations>' +
      table(row('<table:table-cell table:content-validation-name="val1"/>' + num(1) + num(3)) + row('<table:table-cell table:content-validation-name="val2"/>' + num(2), ' table:number-rows-repeated="3"') +
        `<calcext:conditional-formats><calcext:conditional-format calcext:target-range-address="Sheet1.B1:Sheet1.B4"><calcext:condition calcext:apply-style-name="Good" calcext:value="&gt;[.C$1]" calcext:base-cell-address="Sheet1.B1"/><calcext:condition calcext:apply-style-name="Good" calcext:value="between(1,[.C1])" calcext:base-cell-address="Sheet1.B1"/><calcext:condition calcext:apply-style-name="Good" calcext:value="duplicate" calcext:base-cell-address="Sheet1.B1"/><calcext:condition calcext:apply-style-name="Good" calcext:value="formula-is([.$B1]&gt;1)" calcext:base-cell-address="Sheet1.B1"/><calcext:condition calcext:apply-style-name="Good" calcext:value="contains-text(&quot;x&quot;)" calcext:base-cell-address="Sheet1.B1"/></calcext:conditional-format>
        <calcext:conditional-format calcext:target-range-address="Sheet1.C1:Sheet1.C9"><calcext:color-scale><calcext:color-scale-entry calcext:value="0" calcext:type="minimum" calcext:color="#ff0000"/><calcext:color-scale-entry calcext:value="0" calcext:type="maximum" calcext:color="#00ff00"/></calcext:color-scale></calcext:conditional-format><calcext:conditional-format calcext:target-range-address="Sheet1.D1:Sheet1.D9"><calcext:icon-set calcext:icon-set-type="3Arrows"><calcext:formatting-entry calcext:value="0" calcext:type="percent"/><calcext:formatting-entry calcext:value="33" calcext:type="percent"/><calcext:formatting-entry calcext:value="67" calcext:type="percent"/></calcext:icon-set></calcext:conditional-format></calcext:conditional-formats>`) +
      table(row(num(1, ' table:style-name="ce1"')) + row(num(2, ' table:style-name="ce1"')), 'Old'),
      '<style:style style:name="ce1" style:family="table-cell" style:parent-style-name="Default"><style:map style:condition="cell-content-is-between(1,5)" style:apply-style-name="Good"/><style:map style:condition="is-true-formula([.B1]=1)" style:apply-style-name="Good" style:base-cell-address="Old.A1"/></style:style>', { common })
    const p = wb.sheets[0].props, style = { font: { color: '#006600' }, fill: { color: '#CCFFCC' } }
    expect(p.dataValidations.map((v) => [v.ranges.map(formatRange), v.type, v.operator, v.formulas, v.allowBlank, v.errorStyle, v.errorMessage])).toEqual([
      [['A1'], 'list', undefined, ['=Sheet1!$C$1:$C$3'], false, 'information', 'Pick one'], [['A2:A4'], 'textLength', 'lessThanOrEqual', ['B1'], true, undefined, undefined]
    ])
    const rules = p.conditionalFormats.map((c) => [c.ranges.map(formatRange).join(' '), ...c.rules])
    expect(rules).toEqual([
      ['B1:B4', { type: 'cellIs', operator: 'greaterThan', values: ['C$1'], style }], ['B1:B4', { type: 'cellIs', operator: 'between', values: ['1', 'C1'], style }], ['B1:B4', { type: 'duplicateValues', unique: false, style }],
      ['B1:B4', { type: 'expression', formula: '$B1>1', style }], ['B1:B4', { type: 'containsText', operator: 'contains', text: 'x', style }],
      ['C1:C9', expect.objectContaining({ type: 'colorScale' })], ['D1:D9', expect.objectContaining({ type: 'iconSet', iconSet: '3Arrows' })]
    ])
    expect(wb.sheets[1].props.conditionalFormats.map((c) => [c.ranges.map(formatRange).join(' '), c.rules[0].type])).toEqual([['A1:A2', 'cellIs'], ['A1:A2', 'expression']])
    expect(lost).toEqual([])
  })

  it('protected sheets keep their password; files with one to open are refused', async () => {
    const { wb } = await read(table('<loext:table-protection loext:select-protected-cells="true" loext:select-unprotected-cells="true" loext:insert-rows="true"/>' + row(num(1)), 'Sheet1', ' table:protected="true" table:protection-key="W6ph5Mm5Pz8GgiULbPgzG37mj9g=" table:protection-key-digest-algorithm="http://www.w3.org/2000/09/xmldsig#sha1"'))
    expect(wb.sheets[0].props.protection).toMatchObject({ password: { algorithm: 'SHA-1', hash: 'W6ph5Mm5Pz8GgiULbPgzG37mj9g=', salt: '', spin: 0 } })
    await expect(odsToPackage(await ods(table(''), '', { manifest: '<manifest:manifest><manifest:file-entry><manifest:encryption-data/></manifest:file-entry></manifest:manifest>' }))).rejects.toThrow('protected with a password')
  })

  it('survives nonsense', async () => {
    const huge = await read(table(row(num(1, ' table:number-columns-repeated="16384"'), ' table:number-rows-repeated="1048576"')))
    expect([huge.wb.sheets[0].getValue(0, 0), huge.lost]).toEqual([1, ['a damaged part of the file']])
    const deep = await read(table(row(`<table:table-cell office:value-type="string"><text:p>${'<text:span>'.repeat(5000)}x</text:p></table:table-cell>`) + row(num(5))))
    expect(deep.lost).toEqual(['a damaged part of the file'])
    expect((await read(table(row(num(1) + num(2)) + '<table:table-row><table:table-cell office:value-type="float" office:val'))).wb.sheets[0].getValue(0, 1)).toBe(2)
    expect((await read(table(row(str('&#x99999999;&bad;ok')), 'a/b*c'))).wb.sheets[0].name).toBe('a_b_c')
  }, 60_000)
})
