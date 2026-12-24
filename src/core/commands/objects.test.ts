import { describe, expect, it } from 'vitest'
import { createEngine } from '../engine'
import { placeAll, sheetAxes } from '../shapes/place'
import type { ShapeDef } from '../shapes/types'
import { Workbook } from '../model/workbook'
import {
  addChart, addImage, addShape, alignObjects, cannotGroup, copyObjects, deleteObjects, duplicateObjects, findObject, groupObjects, moveInOrder, operateControl, pasteObjects, reorderObjects,
  setControl, setObjectAnchors, sheetObjects, ungroupObjects, updateObjects
} from './objects'
import { protectSheet, unprotectSheet } from './protection'
import { PROTECTED_CELL } from '../model/protection'
import { addSheet, createTable, deleteRows, duplicateSheet, formatRange, insertRows, insertTableRows, renameSheet, setCellInput } from './index'

const PNG = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=='
const setup = () => {
  const wb = new Workbook()
  createEngine(wb)
  const s = wb.sheets[0], id = s.id
  const rect = (name: string, x: number, y: number, w = 60, h = 40, more: Partial<ShapeDef> = {}) => addShape(wb, id, { id: name, kind: 'shape', geom: { preset: 'rect' }, ...more }, { x, y, w, h })
  const at = (oid: string) => { const p = placeAll(s.props, sheetAxes(s)).find((q) => q.ref.obj.id === oid)!.place; return [p.x, p.y, p.w, p.h].map((v) => Math.round(v)) }
  const shape = (oid: string) => findObject(wb, id, oid)!.obj as ShapeDef
  return { wb, s, id, rect, at, shape }
}
const order = (wb: Workbook, id: string) => sheetObjects(wb, id).map((r) => r.obj.id)

describe('shapes on a sheet', () => {
  it('get names, places and an order, and go with one undo', () => {
    const { wb, id, rect, at, shape } = setup()
    rect('a', 10, 20); rect('b', 100, 20); addShape(wb, id, { id: 't', kind: 'shape', geom: { preset: 'rect' }, textBox: true }, { x: 5, y: 5, w: 90, h: 30 })
    expect(['a', 'b', 't'].map((x) => shape(x).name)).toEqual(['Rectangle 1', 'Rectangle 2', 'TextBox 1'])
    expect(at('b')).toEqual([100, 20, 60, 40])
    wb.undo()
    expect(order(wb, id)).toEqual(['a', 'b'])
    wb.undo(); wb.undo()
    expect(wb.getSheet(id)!.props.shapes).toBeUndefined()
  })
  it('move, turn and keep how they follow the cells', () => {
    const { wb, id, rect, at, shape } = setup()
    rect('a', 10, 120)
    updateObjects(wb, id, [{ id: 'a', place: { x: 50, w: 100, rot: 90 }, placement: 'move' }])
    expect(at('a')).toEqual([50, 120, 100, 40])
    expect(shape('a')).toMatchObject({ rot: 90, anchor: { ext: { w: 40, h: 100 } } })
    updateObjects(wb, id, [{ id: 'a', place: { y: 160 }, set: { fill: { color: '#FF0000' } } }])
    expect(shape('a').anchor.ext).toEqual({ w: 40, h: 100 })
    updateObjects(wb, id, [{ id: 'a', place: { rot: 0 }, set: { fill: undefined } }])
    expect('rot' in shape('a') || 'fill' in shape('a')).toBe(false)
    expect(at('a')).toEqual([50, 160, 100, 40])
  })
  it('align and distribute by what they cover', () => {
    const { wb, id, rect, at } = setup()
    rect('a', 0, 100, 40, 40); rect('b', 70, 130, 40, 40); rect('c', 300, 110, 100, 20, { rot: 90 })
    alignObjects(wb, id, ['a', 'b', 'c'], 'distributeH')
    expect(at('b')[0]).toBe(170) // the turned one covers 340 to 360
    alignObjects(wb, id, ['a', 'b', 'c'], 'bottom')
    expect([at('a')[1], at('b')[1], at('c')[1]]).toEqual([130, 130, 110])
    wb.undo()
    expect(at('b')).toEqual([170, 130, 40, 40])
  })
})

describe('groups', () => {
  it('hold their members in place, through scaling and back', () => {
    const { wb, id, rect, at, shape } = setup()
    rect('a', 100, 100); rect('b', 200, 150); rect('c', 0, 0)
    addImage(wb, id, { id: 'p', src: PNG, anchor: { from: { row: 0, col: 0 }, to: { row: 1, col: 1 } } })
    const g = groupObjects(wb, id, ['a', 'b'], 'g')
    expect(at('g')).toEqual([100, 100, 160, 90])
    expect([at('a'), at('b')]).toEqual([[100, 100, 60, 40], [200, 150, 60, 40]])
    expect(order(wb, id)).toEqual(['g', 'a', 'b', 'c', 'p'])
    updateObjects(wb, id, [{ id: g, place: { x: 0, w: 320 } }])
    expect(at('b')).toEqual([200, 150, 120, 40])
    // Moving a member makes the group fit again.
    updateObjects(wb, id, [{ id: 'b', place: { x: 300, y: 200 } }])
    expect(at('b')).toEqual([300, 200, 120, 40])
    expect(at('g')).toEqual([0, 100, 420, 140])
    expect(at('a')).toEqual([0, 100, 120, 40])
    const outer = groupObjects(wb, id, ['g', 'p'], 'outer')
    updateObjects(wb, id, [{ id: outer, place: { rot: 90 } }])
    const turned = at('b')
    expect(ungroupObjects(wb, id, [outer]).sort()).toEqual(['g', 'p'])
    expect(at('b')).toEqual(turned)
    ungroupObjects(wb, id, ['g'])
    expect(at('b')).toEqual(turned)
    expect(shape('b')).toMatchObject({ rot: 90 })
    expect('group' in shape('b') || 'inGroup' in shape('b')).toBe(false)
    expect(order(wb, id)).toEqual(['c', 'a', 'b', 'p'])
  })
  it('of one dissolve, and deleting a group deletes what is in it', () => {
    const { wb, id, rect, at } = setup()
    rect('a', 100, 100); rect('b', 200, 150); rect('c', 0, 0); rect('d', 50, 0)
    groupObjects(wb, id, ['a', 'b'], 'g'); groupObjects(wb, id, ['g', 'c'], 'h')
    deleteObjects(wb, id, ['b'])
    expect(order(wb, id)).toEqual(['h', 'a', 'c', 'd'].sort((x, y) => order(wb, id).indexOf(x) - order(wb, id).indexOf(y)))
    expect(at('a')).toEqual([100, 100, 60, 40])
    deleteObjects(wb, id, ['h'])
    expect(order(wb, id)).toEqual(['d'])
    wb.undo(); wb.undo()
    expect(order(wb, id)).toHaveLength(6)
  })
  it('refuses what cannot be grouped', () => {
    const { wb, id, rect } = setup()
    rect('a', 0, 0)
    addShape(wb, id, { id: 'k', kind: 'other', other: { what: 'Ink' } }, { x: 0, y: 0, w: 9, h: 9 })
    expect(cannotGroup(wb, id, ['a'])).toBeTruthy()
    expect(() => groupObjects(wb, id, ['a', 'k'])).toThrow('cannot be part')
  })
  it('hold form controls, which go on working and never turn', () => {
    const { wb, id, rect, at, shape } = setup()
    rect('a', 0, 0)
    addShape(wb, id, { id: 'k', kind: 'control', control: { type: 'checkBox', cell: 'F9' } }, { x: 100, y: 40, w: 80, h: 20 })
    groupObjects(wb, id, ['a', 'k'], 'g')
    expect(at('k')).toEqual([100, 40, 80, 20])
    updateObjects(wb, id, [{ id: 'g', place: { x: 50, rot: 30 } }])
    expect(shape('g').rot).toBeUndefined()
    expect(at('k')).toEqual([150, 40, 80, 20])
    operateControl(wb, id, 'k', { part: 'press' })
    expect(wb.sheets[0].getValue(8, 5)).toBe(true)
    ungroupObjects(wb, id, ['g'])
    expect(shape('k')).toMatchObject({ kind: 'control', control: { checked: true } })
    expect(at('k')).toEqual([150, 40, 80, 20])
  })
  it('hold charts too', () => {
    const { wb, id, rect, at } = setup()
    rect('a', 0, 0)
    addChart(wb, id, { id: 'c', type: 'column', series: [], anchor: { from: { row: 5, col: 2 }, to: { row: 15, col: 6 } } })
    const was = at('c')
    groupObjects(wb, id, ['a', 'c'], 'g')
    expect(at('c')).toEqual(was)
    updateObjects(wb, id, [{ id: 'g', place: { x: 30, y: 10 } }])
    expect(at('c')).toEqual([was[0] + 30, was[1] + 10, was[2], was[3]])
  })
})

describe('connectors', () => {
  const glued = () => {
    const t = setup()
    t.rect('a', 100, 100, 80, 53); t.rect('b', 300, 220, 80, 53)
    addShape(t.wb, t.id, { id: 'l', kind: 'line', geom: { preset: 'bentConnector3' }, line: { color: 'accent1' }, ends: { start: { id: 'a', site: 3 }, end: { id: 'b', site: 1 } } }, { x: 0, y: 0, w: 1, h: 1 })
    return t
  }
  it('follow their shapes, also when those are in a group', () => {
    const { wb, id, at, shape } = glued()
    expect(at('l')).toEqual([180, 127, 120, 120])
    updateObjects(wb, id, [{ id: 'b', place: { y: 320 } }])
    expect(at('l')).toEqual([180, 127, 120, 220])
    groupObjects(wb, id, ['a', 'l'], 'g')
    updateObjects(wb, id, [{ id: 'b', place: { x: 400 } }])
    expect(at('l')).toEqual([180, 127, 220, 220])
    expect(at('g')).toEqual([100, 100, 300, 247])
    updateObjects(wb, id, [{ id: 'g', place: { x: 50 } }])
    expect(at('l')).toEqual([130, 127, 270, 220])
    expect(shape('l').ends).toEqual({ start: { id: 'a', site: 3 }, end: { id: 'b', site: 1 } })
  })
  it('let go when dragged away or when a shape is deleted', () => {
    const { wb, id, at, shape } = glued()
    updateObjects(wb, id, ['a', 'b', 'l'].map((x) => ({ id: x, place: { x: at(x)[0] + 10 } })))
    expect(shape('l').ends).toBeDefined()
    deleteObjects(wb, id, ['b'])
    expect(shape('l').ends).toEqual({ start: { id: 'a', site: 3 } })
    updateObjects(wb, id, [{ id: 'l', place: { x: 0 } }])
    expect(shape('l').ends).toBeUndefined()
  })
})

describe('copies and order', () => {
  it('keep groups and connections among themselves, with fresh names', () => {
    const { wb, id, rect, at, shape } = setup()
    rect('a', 100, 100); rect('b', 200, 200, 60, 40, { name: 'Total' })
    addShape(wb, id, { id: 'l', kind: 'line', geom: { preset: 'straightConnector1' }, ends: { start: { id: 'a', site: 3 }, end: { id: 'b', site: 1 } }, line: { color: '#000000' } }, { x: 0, y: 0, w: 1, h: 1 })
    groupObjects(wb, id, ['a', 'l'], 'g')
    expect(duplicateObjects(wb, id, ['g', 'b'], { x: 20, y: 20 }, 'n')).toHaveLength(2)
    const copy = wb.getSheet(id)!.props.shapes!.filter((s) => s.id.startsWith('n'))
    expect(copy.map((s) => s.name).sort()).toEqual(['Group 2', 'Rectangle 2', 'Straight Connector 2', 'Total'])
    const line = copy.find((s) => s.kind === 'line')!, box = copy.find((s) => s.name === 'Total')!
    expect(line.ends!.end!.id).toBe(box.id)
    expect(line.group).toBe(copy.find((s) => s.kind === 'group')!.id)
    expect(at(box.id)).toEqual([220, 220, 60, 40])
    expect(shape('l').ends!.end!.id).toBe('b')
  })
  it('paste on another sheet in the same size, their references naming the sheet they came from', () => {
    const { wb, id, rect } = setup(), other = addSheet(wb, 'Other')
    rect('a', 100, 100, 61, 43, { textLink: '$A$1' })
    other.colWidths.set(0, 300)
    const [n] = pasteObjects(wb, other.id, copyObjects(wb, id, ['a']), { at: { x: 5, y: 6 } }, 'p')
    const p = placeAll(other.props, sheetAxes(other))[0]
    expect(p.place).toMatchObject({ x: 5, y: 6, w: 61, h: 43 })
    expect((findObject(wb, other.id, n)!.obj as ShapeDef).textLink).toBe(`${wb.sheets[0].name}!$A$1`)
  })
  it('several go forward and backward together', () => {
    const { wb, id, rect } = setup()
    for (const x of ['a', 'b', 'c', 'd']) rect(x, 0, 0)
    reorderObjects(wb, id, ['a', 'b'], 'forward')
    expect(order(wb, id)).toEqual(['c', 'a', 'b', 'd'])
    reorderObjects(wb, id, ['a', 'b'], 'front')
    expect(order(wb, id)).toEqual(['c', 'd', 'a', 'b'])
    reorderObjects(wb, id, ['b'], 'back')
    expect(order(wb, id)).toEqual(['b', 'c', 'd', 'a'])
    moveInOrder(wb, id, 'a', 'c', 'behind')
    expect(order(wb, id)).toEqual(['b', 'a', 'c', 'd'])
  })
})

describe('objects and the cells under them', () => {
  it('move, size or stay with inserted and deleted rows', () => {
    const { wb, id, rect, at } = setup(), h = wb.sheets[0].props.defaultRowHeight
    rect('size', 0, 2 * h, 50, 4 * h); rect('move', 100, 2 * h, 50, 4 * h); rect('free', 200, 2 * h, 50, 4 * h)
    updateObjects(wb, id, [{ id: 'move', placement: 'move' }, { id: 'free', placement: 'free' }])
    insertRows(wb, id, 3, 2)
    expect([at('size')[3], at('move')[3], at('free')[3]]).toEqual([6 * h, 4 * h, 4 * h])
    insertRows(wb, id, 0, 1)
    expect([at('size')[1], at('move')[1], at('free')[1]]).toEqual([3 * h, 3 * h, 2 * h])
    deleteRows(wb, id, 2, 12)
    expect(order(wb, id)).toEqual(['move', 'free'])
    wb.undo()
    expect(at('size')).toEqual([0, 3 * h, 50, 6 * h])
  })
  it('move with rows inserted in a table when they lie on its columns', () => {
    const { wb, id, at } = setup(), h = wb.sheets[0].props.defaultRowHeight
    ;['A', '1', '2'].forEach((v, i) => setCellInput(wb, id, i, 0, v))
    ;['B', '3', '4'].forEach((v, i) => setCellInput(wb, id, i, 1, v))
    createTable(wb, id, { start: { row: 0, col: 0 }, end: { row: 2, col: 1 } }, { headers: true })
    setCellInput(wb, id, 20, 0, 'below') // forces cells to shift
    setCellInput(wb, id, 3, 0, 'under')
    addChart(wb, id, { id: 'c', type: 'column', series: [], anchor: { from: { row: 6, col: 0 }, to: { row: 12, col: 2 } } })
    addImage(wb, id, { id: 'p', src: PNG, anchor: { from: { row: 6, col: 1 }, to: { row: 12, col: 4 } } })
    insertTableRows(wb, wb.getSheet(id)!.props.tables[0].id, 1, 2)
    expect([at('c')[1], at('p')[1]]).toEqual([8 * h, 6 * h])
  })
  it('references follow edits, renames and a copied sheet', () => {
    const { wb, id, rect, shape } = setup(), name = wb.sheets[0].name
    rect('a', 100, 100, 60, 40, { textLink: `${name}!$A$5` })
    addShape(wb, id, { id: 'k', kind: 'control', control: { type: 'listBox', cell: '$C$5', range: `${name}!$A$5:$A$9` } }, { x: 0, y: 0, w: 60, h: 60 })
    addImage(wb, id, { id: 'p', src: PNG, source: `${name}!$A$1:$B$6`, anchor: { from: { row: 0, col: 0 }, to: { row: 1, col: 1 } } })
    insertRows(wb, id, 2, 1)
    renameSheet(wb, id, 'Data')
    expect(shape('a').textLink).toBe('Data!$A$6')
    expect(shape('k').control).toMatchObject({ cell: '$C$6', range: 'Data!$A$6:$A$10' })
    expect(wb.getSheet(id)!.props.images[0].source).toBe('Data!$A$1:$B$7')
    const copy = duplicateSheet(wb, id)
    expect(copy.props.shapes!.find((s) => s.id === 'a')!.textLink).toBe(`'${copy.name}'!$A$6`)
    expect(copy.props.images[0].source).toBe(`'${copy.name}'!$A$1:$B$7`)
  })
  it('old anchors keep working for groups and turned shapes', () => {
    const { wb, id, rect, at } = setup()
    rect('a', 100, 100); rect('b', 200, 150)
    groupObjects(wb, id, ['a', 'b'], 'g')
    const h = wb.sheets[0].props.defaultRowHeight, w = wb.sheets[0].props.defaultColWidth
    setObjectAnchors(wb, id, new Map([['a', { from: { row: 1, col: 1 }, to: { row: 3, col: 2 } }]]))
    expect(at('a')).toEqual([w, h, w, 2 * h])
    expect(at('b')).toEqual([200, 150, 60, 40])
  })
})

describe('form controls', () => {
  const controls = () => {
    const x = setup(), add = (oid: string, control: ShapeDef['control'], place = { x: 10, y: 10, w: 80, h: 20 }) => addShape(x.wb, x.id, { id: oid, kind: 'control', control }, place)
    const cell = (row: number, col: number) => x.wb.sheets[0].getValue(row, col)
    return { ...x, add, cell }
  }
  it('write their linked cell, and one undo takes both back', () => {
    const { wb, id, add, cell, shape } = controls()
    add('c', { type: 'checkBox', cell: '$C$1' })
    operateControl(wb, id, 'c', { part: 'press' })
    expect(cell(0, 2)).toBe(true)
    expect(shape('c').control!.checked).toBe(true)
    operateControl(wb, id, 'c', { part: 'press' })
    expect(cell(0, 2)).toBe(false)
    wb.undo(); wb.undo()
    expect(cell(0, 2)).toBeNull()
    expect(shape('c').control!.checked).toBeUndefined()
  })
  it('follow the cell when that is changed', () => {
    const { wb, id, add, cell } = controls()
    add('s', { type: 'spinner', cell: '$C$1', min: 0, max: 10, step: 2, value: 0 })
    setCellInput(wb, id, 0, 2, '4')
    operateControl(wb, id, 's', { part: 'set', value: 6 })
    expect(cell(0, 2)).toBe(6)
    operateControl(wb, id, 's', { part: 'set', value: 99 })
    expect(cell(0, 2)).toBe(10)
  })
  it('choose one option of a group; the linked cell belongs to the whole group', () => {
    const { wb, id, add, cell, shape } = controls()
    add('g', { type: 'groupBox' }, { x: 300, y: 0, w: 200, h: 200 })
    add('a', { type: 'optionButton' }); add('b', { type: 'optionButton' }, { x: 10, y: 40, w: 80, h: 20 }); add('in', { type: 'optionButton' }, { x: 320, y: 40, w: 80, h: 20 })
    setControl(wb, id, 'b', { cell: '$C$1' })
    expect(shape('a').control!.cell).toBe('$C$1')
    expect(shape('in').control!.cell).toBeUndefined()
    operateControl(wb, id, 'b', { part: 'press' })
    expect(cell(0, 2)).toBe(2)
    operateControl(wb, id, 'a', { part: 'press' })
    expect(cell(0, 2)).toBe(1)
    expect(shape('b').control!.checked).not.toBe(true)
  })
  it('pick entries of their list, and keep their links when rows are inserted', () => {
    const { wb, id, add, cell, shape } = controls()
    ;['Red', 'Green'].forEach((t, i) => setCellInput(wb, id, i + 1, 0, t))
    add('l', { type: 'comboBox', range: '$A$2:$A$3', cell: '$C$2' })
    operateControl(wb, id, 'l', { part: 'pick', index: 2 })
    expect(cell(1, 2)).toBe(2)
    insertRows(wb, id, 0, 1)
    expect(shape('l').control).toMatchObject({ range: '$A$3:$A$4', cell: '$C$3' })
  })
  it('refuse a link that is no cell', () => {
    const { wb, id, add } = controls()
    add('c', { type: 'checkBox' })
    expect(() => setControl(wb, id, 'c', { cell: 'nonsense!!' })).toThrow(/not a reference/)
  })
})

describe('objects on a protected sheet', () => {
  it('stay as they are, but for those switched to "not locked"', () => {
    const { wb, id, rect, shape } = setup()
    rect('a', 10, 10); rect('b', 100, 10, 60, 40, { locked: false }); rect('c', 200, 10, 60, 40, { locked: false })
    protectSheet(wb, id)
    for (const t of [
      () => updateObjects(wb, id, [{ id: 'a', place: { x: 50 } }]), () => updateObjects(wb, id, [{ id: 'b', place: { x: 50 } }, { id: 'a', place: { x: 50 } }]),
      () => deleteObjects(wb, id, ['a']), () => rect('d', 1, 1), () => rect('d', 1, 1, 5, 5, { locked: false }), () => reorderObjects(wb, id, ['b'], 'back'),
      () => updateObjects(wb, id, [{ id: 'b', set: { locked: undefined } }])
    ]) expect(t).toThrow(PROTECTED_CELL)
    updateObjects(wb, id, [{ id: 'b', place: { x: 50 }, set: { fill: { color: '#FF0000' } } }])
    expect(shape('b').fill).toEqual({ color: '#FF0000' })
    deleteObjects(wb, id, ['c'])
    expect(order(wb, id)).toEqual(['a', 'b'])
    wb.undo()
    expect(order(wb, id)).toEqual(['a', 'b', 'c'])
    unprotectSheet(wb, id)
    protectSheet(wb, id, ['allowEditObjects'])
    deleteObjects(wb, id, ['a'])
  })
  it('a control works when its cell may be changed', () => {
    const { wb, s, id, shape } = setup()
    addShape(wb, id, { id: 'c', kind: 'control', control: { type: 'checkBox', cell: 'B1' } }, { x: 10, y: 10, w: 80, h: 20 })
    const before = JSON.stringify(shape('c'))
    protectSheet(wb, id)
    expect(() => operateControl(wb, id, 'c', { part: 'press' })).toThrow(PROTECTED_CELL)
    expect([JSON.stringify(shape('c')), s.getValue(0, 1)]).toEqual([before, null])
    unprotectSheet(wb, id)
    formatRange(wb, id, { start: { row: 0, col: 1 }, end: { row: 0, col: 1 } }, { protection: { locked: false } })
    protectSheet(wb, id)
    operateControl(wb, id, 'c', { part: 'press' })
    expect(s.getValue(0, 1)).toBe(true)
  })
})
