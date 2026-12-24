/** Insert > Pictures > Place in Cell / Place over Cells, and the same for pictures that are there. */
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { createEngine } from '../engine'
import { importXlsxFast } from '../io/fastImport'
import { exportXlsx, importXlsx } from '../io/xlsx'
import { boxOf, placeAll, sheetAxes } from '../shapes/place'
import { pictureOf } from '../model/types'
import { Workbook } from '../model/workbook'
import { localAddress } from '../online/pictures'
import * as cmd from './index'
import { addImage, addShape, groupObjects } from './objects'

/** 4 × 2 pixels. */
const PNG = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAYAAAB/qH1jAAAAEUlEQVR42mNk+M9QzwAEYAIAFgcCAfUIcQwAAAAASUVORK5CYII='
const DOT = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=='
function book() {
  const wb = new Workbook(), s = wb.sheets[0]
  createEngine(wb)
  return { wb, s, id: s.id, pic: (row: number, col: number) => pictureOf(s.getValue(row, col)), range: (r1: number, c1: number, r2 = r1, c2 = c1) => ({ start: { row: r1, col: c1 }, end: { row: r2, col: c2 } }) }
}

describe('pictures as contents of cells', () => {
  it('are placed there, with the format of the cell, in one undo step', () => {
    const { wb, id, s, pic, range } = book()
    cmd.setCellInput(wb, id, 1, 1, 'old')
    cmd.formatRange(wb, id, range(1, 1), { fill: { color: '#FFFF00' } })
    cmd.placeInCell(wb, id, { row: 1, col: 1 }, { src: PNG, alt: 'Logo' })
    expect(pic(1, 1)).toEqual({ src: localAddress(PNG), alt: 'Logo', sizing: 0 })
    expect([wb.styles.get(s.styleIdAt(1, 1)).fill?.color, wb.online.pictures.get(localAddress(PNG))]).toEqual(['#FFFF00', PNG])
    // Formulas see the error Excel's do.
    cmd.setCellInput(wb, id, 0, 0, '=IFERROR(B2+1,"error")')
    expect(s.getValue(0, 0)).toBe('error')
    wb.undo(); wb.undo()
    expect(s.getValue(1, 1)).toBe('old')
    wb.redo()
    expect(pic(1, 1)?.alt).toBe('Logo')
  })
  it('go to the first cell of merged ones; what cannot hold one says so', () => {
    const { wb, id, s, pic, range } = book()
    cmd.mergeCells(wb, id, range(2, 0, 3, 1))
    cmd.placeInCell(wb, id, { row: 3, col: 1 }, { src: DOT })
    expect([pic(2, 0)?.src, pic(3, 1)]).toEqual([localAddress(DOT), undefined])
    expect(() => cmd.placeInCell(wb, id, { row: 0, col: 0 }, { src: 'data:image/svg+xml;base64,PHN2Zy8+' })).toThrow(/cannot be placed in a cell/)
    wb.transact('t', () => wb.setCell(id, 5, 0, { value: null, formula: 'ROW(A1:A2)', arrayRange: range(5, 0, 6, 0) }))
    expect(() => cmd.placeInCell(wb, id, { row: 5, col: 0 }, { src: DOT })).toThrow('part of an array')
    wb.transact('t', () => wb.setSheetProp(id, 'protection', { enabled: true }))
    expect(() => cmd.placeInCell(wb, id, { row: 0, col: 0 }, { src: DOT })).toThrow()
    expect(s.getValue(0, 0)).toBeNull()
  })
  it('from above the cells into the one under the corner, and back', () => {
    const { wb, id, s, pic, range } = book()
    const image = addImage(wb, id, { src: PNG, alt: 'Logo', anchor: { from: { row: 4, col: 2, dx: 5, dy: 3 }, to: { row: 9, col: 5 } } }), other = addImage(wb, id, { src: DOT, anchor: { from: { row: 0, col: 0 }, to: { row: 1, col: 1 } } })
    cmd.placeObjectsInCells(wb, id, [image, 'unknown'])
    expect([pic(4, 2), s.props.images.map((i) => i.id)]).toEqual([{ src: localAddress(PNG), alt: 'Logo', sizing: 0 }, [other]])
    wb.undo()
    expect([pic(4, 2), s.props.images.length]).toEqual([undefined, 2])
    wb.redo()
    const [back] = cmd.placeOverCells(wb, id, [range(0, 0, 20, 20), range(4, 2)]), made = s.props.images.find((i) => i.id === back)!
    expect([s.props.images.length, made.src, made.alt, pic(4, 2)]).toEqual([2, PNG, 'Logo', undefined])
    // As large as the cell showed it: whole, twice as wide as high.
    const axes = sheetAxes(s), box = boxOf({ ...made }, axes), h = axes.rows.offset(5) - axes.rows.offset(4), w = axes.cols.offset(3) - axes.cols.offset(2)
    expect(box.w / box.h).toBeCloseTo(2, 1)
    expect([Math.round(box.h) === h || Math.round(box.w) === w, box.x >= axes.cols.offset(2), box.y >= axes.rows.offset(4)]).toEqual([true, true, true])
    wb.undo()
    expect([pic(4, 2)?.alt, s.props.images.length]).toEqual(['Logo', 1])
    expect(() => cmd.placeOverCells(wb, id, [range(0, 0)])).toThrow('no picture in the selected cells')
  })
  it('leave their group, whose other objects stay where they are', () => {
    const { wb, id, s, pic } = book(), rect = { kind: 'shape' as const, geom: { preset: 'rect' as const } }
    const image = addImage(wb, id, { src: PNG, anchor: { from: { row: 6, col: 3, dx: 4, dy: 4 }, to: { row: 9, col: 5 } } })
    addShape(wb, id, { ...rect, id: 'box' }, { x: 10, y: 10, w: 50, h: 30 })
    addShape(wb, id, { ...rect, id: 'line', kind: 'line', geom: { preset: 'line' }, ends: { start: { id: 'box', site: 0 }, end: { id: image, site: 1 } } }, { x: 20, y: 20, w: 50, h: 30 })
    const at = () => placeAll(s.props, sheetAxes(s)).find((p) => p.ref.obj.id === 'box')!.place, was = at()
    groupObjects(wb, id, ['box', image], 'g')
    cmd.placeObjectsInCells(wb, id, [image])
    expect([pic(6, 3)?.src, s.props.images.length]).toEqual([localAddress(PNG), 0])
    expect([at().x, at().y, at().w]).toEqual([was.x, was.y, was.w])
    // A group of one is no group, and nothing is glued to what is gone.
    expect(s.props.shapes!.map((o) => [o.id, o.group, o.ends?.end])).toEqual([['box', undefined, undefined], ['line', undefined, undefined]])
    wb.undo()
    expect([pic(6, 3), s.props.images[0].group]).toEqual([undefined, 'g'])
  })
  it('are saved as Excel does it, and come back', async () => {
    const { wb, id } = book()
    cmd.placeInCell(wb, id, { row: 0, col: 0 }, { src: PNG, alt: 'Logo' })
    const bytes = await exportXlsx(wb), zip = await JSZip.loadAsync(bytes)
    expect(await zip.file('xl/worksheets/sheet1.xml')!.async('string')).toContain('<c r="A1" t="e" vm="1"><v>#VALUE!</v></c>')
    expect(await zip.file('xl/richData/rdrichvaluestructure.xml')!.async('string')).toContain('<s t="_localImage"><k n="_rvRel:LocalImageIdentifier" t="i"/><k n="CalcOrigin" t="i"/><k n="Text" t="s"/></s>')
    for (const read of [importXlsx, importXlsxFast]) {
      const back = await read(bytes.slice())
      expect(pictureOf(back.sheets[0].getValue(0, 0))).toEqual({ src: localAddress(PNG), alt: 'Logo', sizing: 0 })
      createEngine(back)
      expect(cmd.placeOverCells(back, back.sheets[0].id, [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }])).toHaveLength(1)
      expect(back.sheets[0].props.images[0].src).toBe(PNG)
    }
  })
})
