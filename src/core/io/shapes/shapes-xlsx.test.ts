import { describe, expect, it } from 'vitest'
import { exportXlsx, importXlsx } from '..'
import { openXml } from '../ooxml'
import * as cmd from '../../commands'
import * as obj from '../../commands/objects'
import { createEngine } from '../../engine'
import { Workbook } from '../../model/workbook'
import { newControl } from '../../shapes/controls'
import { placeAll, placementOf, sheetAxes } from '../../shapes/place'
import type { ControlType, ShapeDef } from '../../shapes/types'

const A = 'http://schemas.openxmlformats.org/drawingml/2006/main', XDR = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing'
const corner = (tag: string, col: number, row: number) => `<xdr:${tag}><xdr:col>${col}</xdr:col><xdr:colOff>63500</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>63500</xdr:rowOff></xdr:${tag}>`
const anchored = (row: number, body: string, attrs = '') => `<xdr:twoCellAnchor${attrs}>${corner('from', 1, row)}${corner('to', 3, row + 4)}${body}<xdr:clientData/></xdr:twoCellAnchor>`
const STYLE = '<xdr:style><a:lnRef idx="2"><a:schemeClr val="accent1"><a:shade val="15000"/></a:schemeClr></a:lnRef><a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></xdr:style>'
const nv = (id: number, name: string, guid = '') => `<xdr:cNvPr id="${id}" name="${name}"${guid ? `><a:extLst><a:ext uri="{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}"><a16:creationId xmlns:a16="http://schemas.microsoft.com/office/drawing/2014/main" id="${guid}"/></a:ext></a:extLst></xdr:cNvPr>` : '/>'}`
/** As Excel writes them: a shape with bevel and glow, a group in a group, a connector glued to two shapes. */
const GUID = '{9303AEC7-4488-9EFD-AFC4-3BC855136E84}'
const fancy = `<xdr:sp macro="" textlink=""><xdr:nvSpPr>${nv(2, 'Fancy', GUID)}<xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="673100" y="254000"/><a:ext cx="1219200" cy="762000"/></a:xfrm><a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 30000"/></a:avLst></a:prstGeom><a:solidFill><a:schemeClr val="accent2"><a:lumMod val="75000"/><a:alpha val="50000"/></a:schemeClr></a:solidFill><a:effectLst><a:glow rad="101600"><a:srgbClr val="FF8000"/></a:glow></a:effectLst><a:sp3d><a:bevelT/></a:sp3d></xdr:spPr>${STYLE}<xdr:txBody><a:bodyPr vertOverflow="clip" horzOverflow="clip" rtlCol="0" anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US" sz="1400" b="1" kern="0"><a:solidFill><a:srgbClr val="FFFF00"/></a:solidFill></a:rPr><a:t>Hi </a:t></a:r><a:r><a:rPr lang="en-US" sz="1100" i="1"/><a:t>there</a:t></a:r></a:p></xdr:txBody></xdr:sp>`
const plain = (id: number, name: string, x: number, y: number) => `<xdr:sp macro="" textlink=""><xdr:nvSpPr>${nv(id, name)}<xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="190500" cy="190500"/></a:xfrm><a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom></xdr:spPr>${STYLE}</xdr:sp>`
const grp = (id: number, name: string, body: string) => `<xdr:grpSp><xdr:nvGrpSpPr>${nv(id, name)}<xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr><a:xfrm><a:off x="673100" y="1270000"/><a:ext cx="1219200" cy="762000"/><a:chOff x="0" y="0"/><a:chExt cx="1219200" cy="762000"/></a:xfrm></xdr:grpSpPr>${body}</xdr:grpSp>`
const line = `<xdr:cxnSp macro=""><xdr:nvCxnSpPr>${nv(9, 'Glue')}<xdr:cNvCxnSpPr><a:stCxn id="2" idx="2"/><a:endCxn id="10" idx="0"/></xdr:cNvCxnSpPr></xdr:nvCxnSpPr><xdr:spPr><a:xfrm><a:off x="673100" y="254000"/><a:ext cx="1219200" cy="762000"/></a:xfrm><a:prstGeom prst="bentConnector3"><a:avLst/></a:prstGeom><a:ln w="19050"><a:tailEnd type="triangle"/></a:ln></xdr:spPr>${STYLE.replace('idx="2"', 'idx="1"')}</xdr:cxnSp>`
const DRAWING = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<xdr:wsDr xmlns:xdr="${XDR}" xmlns:a="${A}">${anchored(1, fancy)}${anchored(7, grp(3, 'Outer', plain(4, 'Dot', 0, 0) + grp(5, 'Inner', plain(6, 'Deep', 190500, 190500))))}${anchored(13, plain(10, 'Target', 0, 0), ' editAs="oneCell"')}${anchored(2, line)}</xdr:wsDr>`

const newBook = () => { const wb = new Workbook(); createEngine(wb); return wb }
const open = async (bytes: Uint8Array) => { const wb = await importXlsx(bytes); createEngine(wb); return wb }
const partOf = async (bytes: Uint8Array, re: RegExp) => { const { zip } = await openXml(bytes), name = Object.keys(zip.files).find((n) => re.test(n)); return name ? zip.file(name)!.async('string') : '' }
/** A workbook whose drawing is `xml`. */
const withDrawing = async (xml: string) => {
  const wb = newBook()
  obj.addShape(wb, wb.sheets[0].id, { id: 'x', kind: 'shape', geom: { preset: 'rect' } }, { x: 0, y: 0, w: 10, h: 10 })
  const { zip } = await openXml(await exportXlsx(wb))
  zip.file('xl/drawings/drawing1.xml', xml)
  return open(await zip.generateAsync({ type: 'uint8array' }))
}
const shapes = (wb: Workbook) => wb.sheets[0].props.shapes ?? [], named = (wb: Workbook, name: string) => shapes(wb).find((s) => s.name === name)!
const element = (xml: string, name: string) => { const at = xml.indexOf(`name="${name}"`), from = Math.max(xml.lastIndexOf('<xdr:twoCellAnchor', at), xml.lastIndexOf('<xdr:oneCellAnchor', at)); return xml.slice(from, xml.indexOf('CellAnchor>', at)) }
const place = (wb: Workbook, name: string) => { const p = placeAll(wb.sheets[0].props, sheetAxes(wb.sheets[0])).find((q) => q.ref.obj.name === name)!.place; return [p.x, p.y, p.w, p.h].map(Math.round) }

describe('shapes of an Excel file', () => {
  it('are read with their look, text, groups and connections', async () => {
    const wb = await withDrawing(DRAWING), s = named(wb, 'Fancy')
    expect(s).toMatchObject({ kind: 'shape', geom: { preset: 'roundRect', adj: { adj: 30000 } }, text: { anchor: 'middle', paras: [{ align: 'center', runs: [{ text: 'Hi ', size: 14, bold: true, color: '#FFFF00' }, { text: 'there', italic: true }] }] } })
    expect(named(wb, 'Inner').group).toBe(named(wb, 'Outer').id)
    expect(named(wb, 'Deep').group).toBe(named(wb, 'Inner').id)
    expect(named(wb, 'Glue')).toMatchObject({ kind: 'line', ends: { start: { id: s.id }, end: { id: named(wb, 'Target').id } } })
  })
  it('come out as they were when nothing was done to them', async () => {
    const xml = await partOf(await exportXlsx(await withDrawing(DRAWING)), /drawing1\.xml$/)
    for (const n of ['Fancy', 'Outer', 'Target', 'Glue']) expect(element(xml, n)).toBe(element(DRAWING, n))
  })
  it('take an edit into what Excel wrote and keep what the app does not know', async () => {
    const wb = await withDrawing(DRAWING), id = wb.sheets[0].id, s = named(wb, 'Fancy')
    obj.updateObjects(wb, id, [{ id: s.id, set: { fill: { color: '#00FF00' }, name: 'Green' } }, { id: named(wb, 'Deep').id, set: { fill: { none: true } } }])
    const bytes = await exportXlsx(wb), xml = await partOf(bytes, /drawing1\.xml$/), one = element(xml, 'Green')
    for (const part of [GUID, '<a:glow rad="101600">', '<a:bevelT/>', 'val="00FF00"', 'kern="0"', '<a:gd name="adj" fmla="val 30000"/>']) expect(one).toContain(part)
    expect(one).not.toContain('accent2')
    expect(element(xml, 'Outer')).toContain('<a:noFill/>')
    expect(element(xml, 'Target')).toBe(element(DRAWING, 'Target'))
    const back = await open(bytes)
    expect(named(back, 'Green').fill).toEqual({ color: '#00FF00' })
    expect(named(back, 'Deep').fill).toBeUndefined()
  })
  it('move with inserted rows by the way they are anchored; a glued line follows', async () => {
    const wb = await withDrawing(DRAWING), id = wb.sheets[0].id, before = place(wb, 'Target')
    cmd.insertRows(wb, id, 3, 2)
    const back = await open(await exportXlsx(wb))
    expect(place(back, 'Target')).toEqual([before[0], before[1] + 40, before[2], before[3]])
    expect(place(back, 'Fancy')[3]).toBe(80 + 40)
    expect(['Target', 'Fancy'].map((n) => placementOf(named(back, n).anchor))).toEqual(['move', 'moveAndSize'])
    expect(place(back, 'Glue')).toEqual(place(wb, 'Glue'))
  })
  it('survive a copy of the sheet, and deleting one leaves the others', async () => {
    const wb = await withDrawing(DRAWING), id = wb.sheets[0].id
    cmd.duplicateSheet(wb, id)
    obj.deleteObjects(wb, id, [named(wb, 'Outer').id])
    const back = await open(await exportXlsx(wb))
    expect(shapes(back).map((s) => s.name)).toEqual(['Fancy', 'Target', 'Glue'])
    const copy = back.sheets[1].props.shapes!
    expect(copy.map((s) => s.name)).toEqual(expect.arrayContaining(['Fancy', 'Outer', 'Dot', 'Inner', 'Deep', 'Target', 'Glue']))
    expect(copy.find((s) => s.name === 'Glue')!.ends!.start!.id).toBe(copy.find((s) => s.name === 'Fancy')!.id)
  })
})

describe('shapes made here', () => {
  it('come back from a file the same', async () => {
    const wb = newBook(), id = wb.sheets[0].id
    const add = (s: Partial<ShapeDef> & { id: string }, x: number) => obj.addShape(wb, id, { kind: 'shape', geom: { preset: 'rect' }, ...s }, { x, y: 20, w: 80, h: 50 })
    add({ id: 'a', name: 'Grad', fill: { gradient: { angle: 45, stops: [{ at: 0, color: 'accent1' }, { at: 1, color: '#FF0000', transparency: 0.6 }] } }, line: { color: 'accent2 lumMod:75000', width: 3, dash: 'dash' }, shadow: { color: '#000000', transparency: 0.4, blur: 4, distance: 3, angle: 45 } }, 10)
    add({ id: 'b', name: 'Words', textBox: true, text: { anchor: 'bottom', wrap: false, paras: [{ align: 'right', runs: [{ text: 'One & two', size: 20, bold: true, underline: 'single', color: 'accent3' }] }, { runs: [{ text: 'three' }] }] } }, 120)
    add({ id: 'c', name: 'Turned', geom: { preset: 'rightArrow', adj: { adj1: 30000 } }, rot: 90, flipH: true, alt: 'An arrow', hidden: true }, 260)
    obj.updateObjects(wb, id, [{ id: 'c', placement: 'free' }])
    const back = await open(await exportXlsx(wb)), strip = ({ id: _i, ...s }: ShapeDef) => s
    for (const n of ['Grad', 'Words', 'Turned']) {
      const was = strip(named(wb, n)), now = strip(named(back, n))
      expect(now).toMatchObject(JSON.parse(JSON.stringify({ geom: was.geom, fill: was.fill, line: was.line, shadow: was.shadow, rot: was.rot, flipH: was.flipH, alt: was.alt, hidden: was.hidden, textBox: was.textBox, text: was.text })))
      expect(place(back, n)).toEqual(place(wb, n))
      expect(placementOf(named(back, n).anchor)).toBe(placementOf(named(wb, n).anchor))
    }
  })
})

describe('form controls in files', () => {
  const TYPES: ControlType[] = ['button', 'checkBox', 'optionButton', 'groupBox', 'label', 'listBox', 'comboBox', 'scrollBar', 'spinner']
  const book = () => {
    const wb = newBook(), id = wb.sheets[0].id
    TYPES.forEach((t, i) => { const { w, h, ...c } = newControl(t); obj.addShape(wb, id, { ...c, id: t, name: t }, { x: 200, y: 20 + i * 110, w, h }) })
    obj.setControl(wb, id, 'checkBox', { cell: '$A$1', checked: true })
    obj.setControl(wb, id, 'listBox', { cell: '$A$2', range: '$B$1:$B$3' })
    obj.setControl(wb, id, 'scrollBar', { cell: '$A$3', min: 5, max: 50, step: 5, page: 10, value: 20 })
    obj.updateObjects(wb, id, [{ id: 'button', set: { macro: 'RunMe' } }])
    return wb
  }
  const facts = (wb: Workbook) => TYPES.map((t) => { const s = named(wb, t); return { t, type: s.control!.type, cell: s.control!.cell, range: s.control!.range, min: s.control!.min, max: s.control!.max, value: s.control!.value, macro: s.macro, text: s.text?.paras.map((p) => p.runs.map((r) => r.text).join('')).join('|') } })
  it('keep type, links, limits, caption and macro', async () => {
    const wb = book(), bytes = await exportXlsx(wb), back = await open(bytes)
    expect(facts(back)).toEqual(facts(wb))
    expect(place(back, 'spinner')).toEqual(place(wb, 'spinner'))
    expect(back.sheets[0].getValue(0, 0)).toBe(true)
    // Saved again without a change the parts are the same.
    const again = await exportXlsx(back)
    for (const re of [/ctrlProp3\.xml$/, /vmlDrawing1\.vml$/]) expect(await partOf(again, re)).toBe(await partOf(bytes, re))
  })
  it('are found in files that only have the legacy drawing', async () => {
    const { zip } = await openXml(await exportXlsx(book())), sheet = Object.keys(zip.files).find((n) => /worksheets\/sheet1\.xml$/.test(n))!
    const xml = await zip.file(sheet)!.async('string')
    zip.file(sheet, xml.replace(/<mc:AlternateContent[^>]*><mc:Choice Requires="x14"><controls>[\s\S]*<\/controls><\/mc:Choice>(<mc:Fallback\/>)?<\/mc:AlternateContent>/, '').replace(/<drawing r:id="[^"]*"\/>/, ''))
    expect(await zip.file(sheet)!.async('string')).not.toContain('<controls>')
    const back = await open(await zip.generateAsync({ type: 'uint8array' }))
    expect(shapes(back).map((s) => s.control?.type).sort()).toEqual([...TYPES].sort())
    expect(shapes(back).find((s) => s.control?.type === 'scrollBar')!.control).toMatchObject({ cell: '$A$3', min: 5, max: 50, step: 5 })
  })
  it('follow inserted rows', async () => {
    const wb = book()
    cmd.insertRows(wb, wb.sheets[0].id, 0, 2)
    const back = await open(await exportXlsx(wb))
    expect(named(back, 'listBox').control).toMatchObject({ cell: '$A$4', range: '$B$3:$B$5' })
    expect(await partOf(await exportXlsx(back), /ctrlProp6\.xml$/)).toContain('fmlaRange="$B$3:$B$5"')
  })
})

describe('effects, bent text and grouped controls', () => {
  const effects: Partial<ShapeDef> = {
    shadow: { color: '#112233', transparency: 0.4, blur: 5, distance: 4, angle: 90, inner: true }, glow: { color: 'accent2', transparency: 0.6, size: 8 }, softEdge: 2.5, reflection: { transparency: 0.5, size: 0.35, distance: 4 },
    text: { paras: [{ runs: [{ text: 'Wavy' }] }], warp: { preset: 'textWave1', adj: 0.2 } }
  }
  it('go through a file', async () => {
    const wb = newBook(), id = wb.sheets[0].id
    obj.addShape(wb, id, { id: 'x', kind: 'shape', name: 'Art', geom: { preset: 'rect' }, ...effects }, { x: 10, y: 10, w: 100, h: 50 })
    const bytes = await exportXlsx(wb), xml = await partOf(bytes, /drawing1\.xml$/)
    // Excel refuses effects in another order.
    expect([...xml.matchAll(/<a:(glow|innerShdw|reflection|softEdge)\b/g)].map((m) => m[1])).toEqual(['glow', 'innerShdw', 'reflection', 'softEdge'])
    const { shadow, glow, softEdge, reflection, text } = named(await open(bytes), 'Art')
    expect({ shadow, glow, softEdge, text: text!.warp }).toEqual({ shadow: effects.shadow, glow: effects.glow, softEdge: 2.5, text: { preset: 'textWave1', adj: 0.2 } })
    expect(reflection).toMatchObject(effects.reflection!)
  })
  it('change without touching the bevel, and go when they are taken away', async () => {
    const wb = await withDrawing(DRAWING), id = wb.sheets[0].id, s = named(wb, 'Fancy')
    expect(s.glow).toEqual({ color: '#FF8000', size: 8 })
    obj.updateObjects(wb, id, [{ id: s.id, set: { glow: undefined, softEdge: 5 } }])
    const one = element(await partOf(await exportXlsx(wb), /drawing1\.xml$/), 'Fancy')
    expect(one).toContain('<a:bevelT/>')
    expect(one).toContain('<a:softEdge rad="63500"/>')
    expect(one).not.toContain('a:glow')
  })
  it('a control in a group comes back in it, where it was', async () => {
    const wb = newBook(), id = wb.sheets[0].id
    obj.addShape(wb, id, { id: 'a', kind: 'shape', name: 'Back', geom: { preset: 'rect' } }, { x: 0, y: 0, w: 200, h: 100 })
    obj.addShape(wb, id, { ...newControl('checkBox'), id: 'k', name: 'Tick' }, { x: 30, y: 40, w: 90, h: 20 })
    obj.setControl(wb, id, 'k', { cell: 'F9' })
    obj.groupObjects(wb, id, ['a', 'k'], 'g')
    const back = await open(await exportXlsx(wb)), k = named(back, 'Tick')
    expect(k).toMatchObject({ kind: 'control', control: { type: 'checkBox', cell: 'F9' } })
    expect(shapes(back).find((s) => s.id === k.group)?.kind).toBe('group')
    expect(place(back, 'Tick')).toEqual([30, 40, 90, 20])
    // Moved with its group in a file that already has it.
    obj.updateObjects(back, back.sheets[0].id, [{ id: k.group!, place: { x: 64 } }])
    expect(place(await open(await exportXlsx(back)), 'Tick')).toEqual([94, 40, 90, 20])
  })
})
