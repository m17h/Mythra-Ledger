/** Table and PivotTable styles somebody made: read from the file, painted, offered, written back. */
import { describe, expect, it } from 'vitest'
import * as cmd from '../commands'
import { createEngine } from '../engine'
import { parseRange } from '../model/address'
import { customStyleGroup, tableCellStyle, tableStyle, type TableCellStyle } from '../model/tableStyles'
import { DEFAULT_THEME } from '../model/theme'
import type { Workbook } from '../model/workbook'
import { newPivotStyle, pivotCellStyle, pivotStyle } from '../pivot/styles'
import { importXlsxFast } from './fastImport'
import { everythingFile } from './preserve/fixture'
import { THEME1_XML } from './save/theme1'
import { exportXlsx, importXlsx, sidecarProps } from './xlsx'

const R = (a: string) => parseRange(a)!
const element = (type: string, dxf: number, size?: number) => `<tableStyleElement type="${type}"${size ? ` size="${size}"` : ''} dxfId="${dxf}"/>`
const file = () => everythingFile(THEME1_XML, {
  edit: (files) => {
    files['xl/styles.xml'] = (files['xl/styles.xml'] as string).replace(/<dxfs count="3">/, '<dxfs count="8">').replace('</dxfs>',
      '<dxf><fill><patternFill patternType="solid"><fgColor theme="4"/><bgColor theme="4"/></patternFill></fill><border><left style="thin"><color rgb="FF00FF00"/></left><top style="medium"><color auto="1"/></top><horizontal style="thin"><color theme="5"/></horizontal></border></dxf>' +
      '<dxf><fill><patternFill><bgColor rgb="FF111111"/></patternFill></fill><border><top style="thin"/><bottom style="double"/></border></dxf><dxf><fill><patternFill><bgColor rgb="FF222222"/></patternFill></fill></dxf>' +
      '<dxf><font><i/><strike/><u/></font></dxf><dxf><fill><patternFill patternType="none"/></fill><font><b val="0"/><color rgb="FF333333"/></font></dxf></dxfs>')
      .replace(/<tableStyles [\s\S]*<\/tableStyles>/, '<tableStyles count="3" defaultTableStyle="House" defaultPivotStyle="Report">' +
        `<tableStyle name="House" pivot="0" count="7">${element('wholeTable', 3)}${element('headerRow', 2)}${element('firstRowStripe', 4, 2)}${element('secondRowStripe', 5)}${element('firstColumn', 6)}${element('firstHeaderCell', 7)}${element('lastColumn', 99)}</tableStyle>` +
        `<tableStyle name="Report" table="0" count="4">${element('wholeTable', 3)}${element('firstRowStripe', 4, 2)}${element('secondRowStripe', 5)}${element('firstRowSubheading', 7)}</tableStyle>` +
        '<tableStyle name="Only a slicer" pivot="0" table="0" count="1"><tableStyleElement type="wholeTable" dxfId="1"/></tableStyle></tableStyles>')
  }
})
const importers = { classic: importXlsx, fast: importXlsxFast }
const open = async (read = importXlsxFast as (b: Uint8Array) => Promise<Workbook>, data?: Uint8Array) => { const wb = await read(data ?? await file()); wb.engine ??= createEngine(wb); return wb }

describe('custom styles of a file', () => {
  for (const [name, read] of Object.entries(importers)) it(`are read, offered and written back (${name})`, async () => {
    let wb = await open(read)
    for (let i = 0; i < 2; i++) {
      expect(wb.props.tableStyles!.map((s) => [s.name, s.table, s.pivot])).toEqual([['House', true, false], ['Report', false, true]])
      expect(wb.props.tableStyles![0].elements).toEqual({
        0: { fill: 'theme:accent1', left: { style: 'thin', color: '#00FF00' }, top: { style: 'medium', color: '#000000' }, horizontal: { style: 'thin', color: 'theme:accent2' } },
        1: { bold: true, color: '#112233' }, 5: { fill: '#111111', top: { style: 'thin', color: '#000000' }, bottom: { style: 'double', color: '#000000' }, size: 2 }, 6: { fill: '#222222' },
        3: { italic: true, strike: true, underline: 'single' }, 9: { color: '#333333' }, 4: {}
      })
      expect(wb.props.defaultStyles).toEqual({ table: 'House', pivot: 'Report' })
      expect(customStyleGroup(wb.props.tableStyles, 'table')).toEqual([{ label: 'Custom', names: ['House'] }])
      expect(customStyleGroup(wb.props.tableStyles, 'pivot')).toEqual([{ label: 'Custom', names: ['Report'] }])
      expect(Object.keys(sidecarProps(wb))).not.toEqual(expect.arrayContaining(['tableStyles']))
      wb = await open(read, new Uint8Array(await exportXlsx(wb)))
    }
  })
  it('new tables and PivotTables take the style the file names for them', async () => {
    const wb = await open(), s = wb.sheets.find((x) => x.name === 'Lists')!
    cmd.setRangeInputs(wb, s.id, { row: 10, col: 0 }, [['a', 'b'], [1, 2]])
    const id = cmd.createTable(wb, s.id, R('A11:B12'), { headers: true })
    expect(s.props.tables.find((t) => t.id === id)!.styleName).toBe('House')
    expect(newPivotStyle(wb)).toBe('Report')
  })
  it('files that name only other default styles keep them', async () => {
    const data = await everythingFile(THEME1_XML, { edit: (f) => { f['xl/styles.xml'] = (f['xl/styles.xml'] as string).replace(/<tableStyles [\s\S]*<\/tableStyles>/, '<tableStyles count="0" defaultTableStyle="TableStyleMedium9" defaultPivotStyle="PivotStyleLight16"/>') } })
    const wb = await open(importXlsxFast, data)
    expect([wb.props.tableStyles, wb.props.defaultStyles]).toEqual([undefined, { table: 'TableStyleMedium9' }])
    expect((await open(importXlsxFast, new Uint8Array(await exportXlsx(wb)))).props.defaultStyles).toEqual({ table: 'TableStyleMedium9' })
  })
  it('paint cells: stripes of several rows, corner cells, colours of the theme', async () => {
    const wb = await open(), theme = DEFAULT_THEME.colors, def = tableStyle('house', theme, wb.props.tableStyles)!
    const t = { range: R('A1:C7'), headerRow: true, totalsRow: false, showBandedRows: true, showBandedColumns: false, showFirstColumn: true, showLastColumn: false }
    const at = (r: number, c: number) => tableCellStyle(def, t, r, c) as TableCellStyle
    expect([1, 2, 3, 4, 5, 6].map((r) => at(r, 1).fill)).toEqual(['#111111', '#111111', '#222222', '#111111', '#111111', '#222222'])
    // The lines of a stripe stand around the stripe, not around each of its rows.
    expect([1, 2].map((r) => [at(r, 1).top?.style, at(r, 1).bottom?.style])).toEqual([['thin', 'thin'], ['thin', 'double']])
    expect(at(1, 1).top?.color).toBe('#000000')
    expect(at(2, 1).top?.color).toBe(theme.accent2)
    expect(at(0, 0)).toMatchObject({ fill: theme.accent1, bold: true, italic: true, strike: true, underline: 'single', color: '#333333', top: { style: 'medium' }, left: { color: '#00FF00' } })
    expect(at(0, 1)).toMatchObject({ bold: true, color: '#112233' })
    expect(at(0, 1).italic).toBeUndefined()
    expect(tableCellStyle(def, { ...t, showFirstColumn: false }, 0, 0)!.color).toBe('#112233')
    // Another theme: other colours, from the same style.
    expect(tableStyle('House', { ...theme, accent1: '#ABCDEF' }, wb.props.tableStyles)!.wholeTable!.fill).toBe('#ABCDEF')
    expect(tableStyle('House', theme)).toBeUndefined()
    expect(tableStyle('TableStyleMedium2', theme, wb.props.tableStyles)).toBe(tableStyle('TableStyleMedium2', theme))
  })
  it('paint PivotTables', async () => {
    const wb = await open(), els = pivotStyle('Report', DEFAULT_THEME.colors, wb.props.tableStyles)!
    const def = { location: { row: 0, col: 0 }, rows: [{ field: 'a' }, { field: 'b' }], styleOptions: { rowStripes: true }, report: { filterRows: 0, filterCells: [], filterCols: 0, headerRows: 1, labelCols: 1, levelCols: [0, 0], rows: 'g00i11i11g00i11i11t00', cols: 'i00', rowLevels: [0, 1], colLevels: [] } }
    expect([0, 1, 2, 3, 4, 5, 6, 7].map((r) => pivotCellStyle(els, def as never, r, 1)!.fill)).toEqual([DEFAULT_THEME.colors.accent1, '#111111', '#111111', '#222222', '#111111', '#111111', '#222222', '#111111'])
    expect(pivotCellStyle(els, def as never, 1, 0)!.color).toBe('#333333')
  })
  it('Convert to Range gives the cells the look', async () => {
    const wb = await open(), s = wb.sheets.find((x) => x.props.tables.length)!, t = s.props.tables[0]
    s.props = { ...s.props, protection: undefined }
    cmd.setTableOptions(wb, t.id, { showFirstColumn: true })
    cmd.convertTableToRange(wb, t.id)
    const { row, col } = t.range.start
    expect(wb.styles.get(s.styleIdAt(row + 1, col))).toMatchObject({ fill: { color: '#111111' }, font: { italic: true, underline: 'single', strike: true } })
  })
})
