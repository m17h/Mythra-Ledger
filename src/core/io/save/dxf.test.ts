import { expect, it } from 'vitest'
import JSZip from 'jszip'
import { exportXlsx, importXlsx } from '../xlsx'
import { importXlsxFast } from '../fastImport'
import { exportLeanPackage } from './prepare'
import { Workbook } from '../../model/workbook'
import { stylesXml } from './leanPackage'
import { elements } from '../ooxml'
import { parseXml, child } from '../xmlTree'

it('emits false differential flags as resets, not omitted properties, in CT_Dxf order', () => {
  const wb = new Workbook()
  const xml = stylesXml(wb, [{ font: { bold: false, italic: false, strike: false }, numberFormat: '0.00', fill: { color: '#ffffff' }, alignment: { horizontal: 'general', wrapText: false, shrinkToFit: false, indent: 0, textRotation: 0 }, border: { bottom: { style: 'thin' } }, protection: { locked: false, hidden: false } }])
  const dxf = elements(xml, 'dxf')[0].source
  for (const flag of ['b', 'i', 'strike']) expect(dxf).toContain(`<${flag} val="0"/>`)
  expect(dxf).toContain('wrapText="0"')
  expect(dxf).toContain('shrinkToFit="0"')
  expect(dxf).toContain('horizontal="general"')
  expect(dxf).toContain('<protection locked="0" hidden="0"/>')
  const root = parseXml(dxf)
  expect(root.children.map(c => c.name)).toEqual(['font', 'numFmt', 'fill', 'alignment', 'border', 'protection'])
  expect(child(root, 'alignment')?.attrs.textRotation).toBe('0')
})

it('a number format set by a conditional format survives editing the rule, in both writers', async () => {
  const code = '"a" 0.0\\-0', rule = { type: 'cellIs', operator: 'greaterThan', values: ['1'], style: { numberFormat: code, font: { bold: true } } }
  const wb = new Workbook(), id = wb.sheets[0].id
  wb.transact('t', () => wb.setSheetProp(id, 'conditionalFormats', [{ id: 'c1', priority: 1, ranges: [{ start: { row: 0, col: 0 }, end: { row: 3, col: 0 } }], rules: [rule] }] as never))
  const lean = async (w: Workbook) => { const zip = new JSZip(); for (const p of await exportLeanPackage(w)) zip.file(p.name, Array.isArray(p.data) ? await new Blob(p.data as never).arrayBuffer() : p.data as never); return zip.generateAsync({ type: 'uint8array' }) }
  for (const write of [lean, exportXlsx]) {
    const bytes = await write(wb), styles = await (await JSZip.loadAsync(bytes)).file('xl/styles.xml')!.async('string')
    expect(elements(elements(styles, 'dxf')[0].body, 'numFmt')[0].attrs.formatCode).toBe(code)
    // As Excel writes it: without our own copy of the rule in the metadata sheet.
    const zip = await JSZip.loadAsync(bytes)
    for (const f of zip.file(/worksheets\/sheet2\.xml$/)) zip.file(f.name, (await f.async('string')).replace(/<sheetData>[\s\S]*<\/sheetData>/, '<sheetData/>'))
    const native = await zip.generateAsync({ type: 'uint8array' })
    for (const read of [importXlsx, importXlsxFast]) {
      const back = (await read(native.slice())).sheets[0].props.conditionalFormats[0].rules[0] as unknown as typeof rule
      expect(back.style.numberFormat).toBe(code)
    }
  }
})
