import { expect, it } from 'vitest'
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
