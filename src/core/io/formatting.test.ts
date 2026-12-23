/** Rich text, theme colours, gradients, patterns, diagonal borders and cell styles in xlsx files, both ways. */
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import * as cmd from '../commands'
import { Workbook } from '../model/workbook'
import { createEngine } from '../engine'
import { parseRange } from '../model/address'
import { BUILTIN_THEMES } from '../model/themes'
import { DEFAULT_THEME } from '../model/theme'
import { STYLE_GROUPS } from '../model/cellStyles'
import type { CellStyle, FillStyle } from '../model/types'
import { exportXlsx, importXlsx } from './xlsx'
import { importXlsxFast } from './fastImport'
import { exportLeanPackage } from './save/prepare'
import { colorAttrs, drawingColor, schemeColor } from './colorXml'
import { isPlainTheme, themeFromXml, themeToXml } from './themeXml'
import { THEME1_XML } from './save/theme1'
import { readCellStyles } from './readCellStyles'

const lean = async (wb: Workbook): Promise<Uint8Array> => {
  const zip = new JSZip()
  for (const p of await exportLeanPackage(wb)) {
    const list = Array.isArray(p.data) ? p.data : [p.data]
    zip.file(p.name, await new Blob(list as never[]).arrayBuffer())
  }
  return zip.generateAsync({ type: 'uint8array' })
}
const importers = { classic: importXlsx, fast: importXlsxFast }
const exporters = { classic: exportXlsx, lean }
const text = async (bytes: Uint8Array, part: string) => (await (await JSZip.loadAsync(bytes)).file(part)?.async('string')) ?? ''
const R = (a: string) => parseRange(a)!
/** A fill without a pattern is a solid one; files say so. */
const plain = <T>(v: T): T => JSON.parse(JSON.stringify(v).replaceAll('"pattern":"solid",', '').replaceAll(',"pattern":"solid"', ''))
const at = (wb: Workbook, r: number, c: number) => plain(wb.styles.get(wb.sheets[0].styleIdAt(r, c)))
const book = () => { const wb = new Workbook(); createEngine(wb); return { wb, id: wb.sheets[0].id } }

const gradient: FillStyle = { gradient: { type: 'linear', degree: 45, stops: [{ position: 0, color: 'theme:lt1' }, { position: 0.4, color: '#FF0000' }, { position: 1, color: 'theme:accent2:-0.25' }] } }
const path: FillStyle = { gradient: { type: 'path', left: 0.5, right: 0.5, top: 0.5, bottom: 0.5, stops: [{ position: 0, color: '#FFFFFF' }, { position: 1, color: 'theme:accent5' }] } }
const PLAIN: [string, CellStyle][] = [
  ['A1', { font: { color: 'theme:accent1:0.4', scheme: 'major', underline: 'double' } }],
  ['A2', { fill: { color: 'theme:accent4:0.7999816888943144' } }],
  ['A3', { fill: { color: 'theme:accent4', pattern: 'darkUp', patternColor: '#FF6633' } }],
  ['A4', { fill: { pattern: 'gray125', patternColor: 'theme:accent6' } }],
  ['A5', { fill: gradient }],
  ['A6', { border: { diagonal: { style: 'thin', color: 'theme:accent1' }, diagonalDown: true } }],
  ['A7', { border: { diagonal: { style: 'double', color: '#00FF00' }, diagonalUp: true, diagonalDown: true, top: { style: 'thick', color: 'theme:accent5:-0.5' } } }],
  ['A9', { numberFormat: '0\\h_)"x\\"' }],
  ['A8', { font: { vertAlign: 'superscript', strike: true, size: 20, name: 'Georgia' } }]
]

describe('formatting in files', { timeout: 60_000 }, () => {
  for (const [i, read] of Object.entries(importers)) for (const [e, write] of Object.entries(exporters)) {
    it(`theme colours, tints, patterns, gradients and diagonals (${i} import, ${e} export)`, async () => {
      const { wb, id } = book()
      for (const [a, s] of PLAIN) cmd.formatRange(wb, id, R(a), s)
      cmd.setCellInput(wb, id, 0, 0, 'x')
      cmd.setSheetProps(wb, id, { tabColor: 'theme:accent2:0.4' })
      cmd.setSheetProps(wb, id, { conditionalFormats: [{ id: 'cf1', ranges: [R('A1:A9')], priority: 1, stopIfTrue: false, rules: [{ type: 'colorScale', colors: ['theme:accent1', '#FFFFFF'], stops: ['min', 'max'] }] }] })
      const bytes = await write(wb)
      const back = await read(bytes)
      const pos = (a: string) => [Number(a.slice(1)) - 1, 0] as const
      for (const [a, s] of PLAIN) expect(at(back, ...pos(a)), a).toEqual(at(wb, ...pos(a)))
      expect(back.sheets[0].props.tabColor).toBe('theme:accent2:0.4')
      expect(JSON.stringify(back.sheets[0].props.conditionalFormats)).toContain('"theme:accent1"')
      expect(back.props.theme).toBeUndefined()
      expect(back.preserved).toBeUndefined()
      const styles = await text(bytes, 'xl/styles.xml')
      expect(styles).toContain('theme="4" tint="0.4"')
      expect(styles).toMatch(/diagonalUp="(1|true)"/)
    })

    it(`runs, cell styles and themes (${i} import, ${e} export)`, async () => {
      const { wb, id } = book()
      const runs = [{ at: 0, font: { bold: true, color: 'theme:accent2:-0.25' } }, { at: 4 }, { at: 6, font: { name: 'Georgia', size: 16, vertAlign: 'subscript' as const } }]
      cmd.setCellRich(wb, id, 0, 0, 'Bold, <&>\n _x0041_ ü', runs)
      cmd.setCellRich(wb, id, 1, 0, 'in a cell that is red', [{ at: 0 }, { at: 3, font: { italic: true } }], { origin: 'user' })
      cmd.formatRange(wb, id, R('A2'), { font: { color: '#FF0000' } })
      cmd.createCellStyle(wb, { name: 'Mine & <yours>', style: { font: { bold: true, color: 'theme:accent3' }, fill: { color: '#00FFFF' }, numberFormat: '0.0' }, parts: ['font', 'fill'] })
      cmd.modifyCellStyle(wb, 'Good', { style: { font: { size: 14 }, fill: path } })
      cmd.applyCellStyle(wb, id, [R('B1')], 'Mine & <yours>')
      cmd.applyCellStyle(wb, id, [R('B2:B3')], 'Good')
      cmd.formatRange(wb, id, R('B3'), { font: { italic: true } })
      cmd.applyCellStyle(wb, id, [R('B4')], '40% - Accent2')
      cmd.applyCellStyle(wb, id, [R('C1:C1048576')], 'Percent')
      cmd.formatRange(wb, id, R('B5'), { fill: path })
      const ion = BUILTIN_THEMES.find((t) => t.name === 'Ion')!
      cmd.setTheme(wb, ion)
      const bytes = await write(wb)
      const back = await read(bytes)
      for (const [r, c] of [[0, 0], [1, 0], [0, 1], [1, 1], [2, 1], [3, 1], [4, 1], [9, 2]] as const) {
        expect(back.sheets[0].getValue(r, c), `${r},${c}`).toEqual(wb.sheets[0].getValue(r, c))
        expect(at(back, r, c), `${r},${c}`).toEqual(at(wb, r, c))
      }
      expect(cmd.cellRuns(back, back.sheets[0].id, 0, 0)).toEqual(runs)
      expect(back.theme).toEqual(ion)
      expect(back.props.defaultFont).toMatchObject({ name: ion.minor, size: 11, scheme: 'minor' })
      const sorted = (w: Workbook) => [...(w.props.cellStyles ?? [])].sort((a, b) => a.name.localeCompare(b.name)).map(({ name, style, parts, custom }) => ({ name, style: plain(style), parts, custom }))
      expect(sorted(back)).toEqual(sorted(wb))
      // Changing the style after a round trip still reaches its cells, and leaves what was done by hand.
      cmd.modifyCellStyle(back, 'Good', { style: { font: { size: 30 }, fill: { color: '#111111' } } })
      expect(at(back, 1, 1)).toMatchObject({ font: { size: 30 }, fill: { color: '#111111' } })
      expect(at(back, 2, 1)).toMatchObject({ font: { size: 14, italic: true }, fill: { color: '#111111' } })
      // Saving again adds nothing.
      const again = await write(await read(bytes))
      // (The library cannot tell which cell styles its cells have, so its importer leaves unused formats once.)
      const first = i === 'fast' ? bytes : again
      expect((await text(await write(await read(first)), 'xl/styles.xml')).replace(/></g, '>\n<')).toBe((await text(first, 'xl/styles.xml')).replace(/></g, '>\n<'))
      expect(await text(again, 'xl/theme/theme1.xml')).toBe(await text(bytes, 'xl/theme/theme1.xml'))
      expect(await text(bytes, 'xl/worksheets/sheet1.xml')).toContain('<rFont val="Georgia"/>')
    })

    it(`all built-in cell styles (${i} import, ${e} export)`, async () => {
      const { wb, id } = book()
      const names = STYLE_GROUPS.flatMap((g) => g.styles.map((s) => s.name))
      names.forEach((n, r) => cmd.applyCellStyle(wb, id, [R(`A${r + 1}`)], n))
      const back = await read(await write(wb))
      names.forEach((n, r) => expect(at(back, r, 0), n).toEqual(at(wb, r, 0)))
      expect(back.props.cellStyles).toBeUndefined()
    })
  }

  it('files without the app\'s sheet: runs of rich text with colours the theme defines', async () => {
    const { wb, id } = book()
    cmd.setCellRich(wb, id, 0, 0, 'ab', [{ at: 0 }, { at: 1, font: { color: 'theme:accent1' } }])
    const zip = await JSZip.loadAsync(await exportXlsx(wb))
    const theme = await zip.file('xl/theme/theme1.xml')!.async('string')
    zip.file('xl/theme/theme1.xml', theme.replace(/(<a:accent1><a:srgbClr val=")[0-9A-F]{6}/, '$1123456'))
    for (const read of Object.values(importers)) {
      const back = await read(await zip.generateAsync({ type: 'uint8array' }))
      expect(cmd.cellRuns(back, back.sheets[0].id, 0, 0)?.[1].font).toEqual({ color: 'theme:accent1' })
      expect(back.color('theme:accent1')).toBe('#123456')
      // Changing the theme here changes the file's own part, not the rest of it.
      expect(back.theme.name).toBe(DEFAULT_THEME.name)
    }
  })

  it('reads only the cell styles of a file, to merge them', async () => {
    const wb = new Workbook()
    cmd.createCellStyle(wb, { name: 'Mine', style: { font: { bold: true }, fill: { color: 'theme:accent3' } }, parts: ['font', 'fill'] })
    const list = await readCellStyles(await lean(wb))
    expect(list.find((s) => s.name === 'Mine')).toMatchObject({ style: { font: { bold: true }, fill: { color: 'theme:accent3' } }, parts: ['font', 'fill'] })
    const other = new Workbook()
    expect(cmd.mergeCellStyles(other, { cellStyles: list }, false)).toBe(1)
    await expect(readCellStyles(new Uint8Array([1, 2, 3]))).rejects.toThrow('not an Excel workbook')
  })

  it('charts follow the theme', async () => {
    const { wb, id } = book()
    cmd.setCellInput(wb, id, 0, 0, '1')
    cmd.setSheetProps(wb, id, { charts: [{ id: 'c1', type: 'column', series: [{ values: 'Sheet1!$A$1:$A$2' }, { values: 'Sheet1!$A$1:$A$2', color: 'theme:accent6:0.4' }], anchor: { from: { row: 3, col: 0 }, to: { row: 9, col: 5 } } }] })
    for (const write of Object.values(exporters)) {
      const bytes = await write(wb)
      const xml = await text(bytes, 'xl/charts/chart1.xml') || await text(bytes, 'xl/charts/cellarChart1.xml')
      expect(xml).toContain('<a:schemeClr val="accent1"/>')
      expect(xml).toContain('<a:schemeClr val="accent6"><a:lumMod val="60000"/><a:lumOff val="40000"/></a:schemeClr>')
      const back = await importXlsx(bytes)
      expect(back.sheets[0].props.charts[0].series.map((s) => s.color)).toEqual([undefined, 'theme:accent6:0.4'])
    }
  })
})

describe('colours and themes as XML', () => {
  it('writes and reads every kind of colour', () => {
    expect(colorAttrs('#a1b2c3')).toBe('rgb="FFA1B2C3"')
    expect(colorAttrs('theme:dk1')).toBe('theme="1"')
    for (const c of ['theme:dk1', 'theme:lt2:-0.1', 'theme:accent3:0.6']) {
      const xml = drawingColor(c), name = /val="(\w+)"/.exec(xml)![1]
      expect(schemeColor(name, [...xml.matchAll(/<a:(lum\w+) val="(\d+)"/g)].map((m) => ({ name: m[1], val: Number(m[2]) })))).toBe(c)
    }
    expect(schemeColor('accent1', [{ name: 'alpha', val: 50000 }])).toBeUndefined()
    expect(schemeColor('phClr', [])).toBeUndefined()
  })
  it('keeps what the model does not know in a theme part', () => {
    const raw = THEME1_XML.replace('</a:theme>', '<a:extLst><a:ext uri="x"/></a:extLst></a:theme>')
    const ion = BUILTIN_THEMES.find((t) => t.name === 'Ion')!
    const xml = themeToXml(ion, raw)
    expect(xml).toContain('<a:ext uri="x"/>')
    expect(themeFromXml(xml)).toEqual(ion)
    expect(themeToXml(ion, xml)).toBe(xml)
    expect(isPlainTheme(xml)).toBe(false)
    expect(isPlainTheme(themeToXml(ion))).toBe(true)
  })
})
