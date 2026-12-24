import { describe, expect, it } from 'vitest'
import * as cmd from '../commands'
import { Workbook } from '../model/workbook'
import type { ShapeDef } from '../shapes/types'
import { createEngine } from '../engine'
import { outline } from '../shapes/geometry'
import { SHAPE_HELP } from './objectSchemas'
import { executeTool, type ToolContext } from './index'

function setup() {
  const wb = new Workbook(); createEngine(wb)
  const a = { row: 0, col: 0 }
  const ctx: ToolContext = { wb, activeSheetId: wb.sheets[0].id, selection: { active: a, ranges: [{ start: a, end: a }] }, dirty: true, setActiveSheet: (id) => { ctx.activeSheetId = id }, setSelection: () => {}, replaceWorkbook: () => {} }
  const call = (name: string, args: unknown = {}) => executeTool(ctx, name, args)
  const s = wb.sheets[0], shape = (args: unknown) => call('shape', args)
  return { wb, ctx, call, shape, s, get: (id: unknown) => s.props.shapes!.find((x) => x.id === id) as ShapeDef, items: () => (shape({ action: 'list' }).items as Record<string, unknown>[]) }
}

describe('Claude shape tool', () => {
  it('adds a formatted shape over a range, in one undo step', () => {
    const { call, shape, s, get, items } = setup()
    const { id } = shape({ action: 'add', preset: 'roundRect', at: 'B2:D6', data: { name: 'Total', text: { text: 'Sum\nof all', bold: true, align: 'center', vertical: 'middle' }, fill: { gradient: { stops: [{ at: 0, color: 'accent1' }, { at: 1, color: '#ffffff' }], angle: 90 } }, line: null, adjust: { adj: 30000 }, link: { target: 'https://example.com' } } })
    expect(get(id)).toMatchObject({ name: 'Total', geom: { preset: 'roundRect', adj: { adj: 30000 } }, fill: { gradient: { angle: 90 } }, text: { anchor: 'middle', look: { bold: true }, paras: [{ align: 'center' }, { align: 'center' }] } })
    expect(get(id).line).toBeUndefined()
    expect(items()).toMatchObject([{ id, name: 'Total', range: 'B2:D6', text: 'Sum\nof all', link: 'https://example.com' }])
    call('undo'); expect(s.props.shapes ?? []).toHaveLength(0)
    call('redo'); expect(items()).toHaveLength(1)
  })

  it('says what slicers filter and what is chosen', () => {
    const { wb, call, items, s } = setup()
    call('write_range', { range: 'A1', values: [['Region', 'Qty'], ['East', 1], ['West', 2]] })
    cmd.createTable(wb, s.id, { start: { row: 0, col: 0 }, end: { row: 2, col: 1 } }); const t = s.props.tables[0]
    const [id] = cmd.insertSlicers(wb, s.id, { target: { table: t.id }, fields: ['Region'] })
    expect(items()[0]).toMatchObject({ kind: 'slicer', slicer: { field: 'Region', table: t.name, filtered: false, items: 2 } })
    cmd.pickSlicer(wb, s.id, id, { items: ['West'] })
    expect(items()[0]).toMatchObject({ slicer: { filtered: true, chosen: ['West'] } })
    expect(() => call('shape', { action: 'update', id, data: { fill: { color: '#ff0000' } } })).toThrow('does not apply')
    call('shape', { action: 'update', id, at: 'E5', width: 120 })
    expect(items()[0]).toMatchObject({ range: expect.stringMatching(/^E5:/), width: 120 })
    call('undo'); expect(items()[0]).not.toMatchObject({ width: 120 })
  })

  it('makes every preset of its own help', () => {
    const { shape, get } = setup()
    for (const p of Object.values(SHAPE_HELP.presets).flat()) {
      const { id } = shape({ action: 'add', preset: p, at: 'B2:D6' })
      expect(outline(get(id).geom!, 100, 80).paths.length, p).toBeGreaterThan(0)
    }
  })

  it('merges a line and text formatting into what is there, and null takes fields away', () => {
    const { shape, get } = setup()
    const { id } = shape({ action: 'add', preset: 'rect', data: { text: 'Hello', alt: 'A box' } })
    const line = get(id).line!
    shape({ action: 'update', id, data: { line: { dash: 'dash' }, text: { color: 'accent2', size: 20 }, alt: null, rotation: -90, hidden: true, print: false, locked: false } })
    expect(get(id)).toMatchObject({ line: { ...line, dash: 'dash' }, rot: 270, hidden: true, noPrint: true, locked: false, text: { look: { color: 'accent2', size: 20 } } })
    expect(get(id)).not.toHaveProperty('alt')
    shape({ action: 'update', id, data: { fill: { transparency: 0.5 }, hidden: false, print: true, locked: true } })
    expect(get(id).fill).toEqual({ color: 'accent1', transparency: 0.5 })
    for (const k of ['hidden', 'noPrint', 'locked']) expect(get(id)).not.toHaveProperty(k)
    shape({ action: 'update', id, preset: 'star5', at: 'F10', width: 50 })
    expect(shape({ action: 'list', id })).toMatchObject({ preset: 'star5', width: 50, text: 'Hello', details: { fill: { transparency: 0.5 } } })
  })

  it('connects shapes by a line that follows them', () => {
    const { shape, get, items } = setup()
    const a = shape({ action: 'add', preset: 'rect', at: 'B2:C4' }).id, b = shape({ action: 'add', preset: 'ellipse', at: 'G2:H4' }).id
    const { id } = shape({ action: 'add', preset: 'elbowArrow', from: { id: a }, to: { id: b } })
    // The right side of the rectangle, the left side of the ellipse.
    expect(get(id).ends).toEqual({ start: { id: a, site: 3 }, end: { id: b, site: 2 } })
    const before = items().find((x) => x.id === id)!
    shape({ action: 'update', id: b, at: 'K12' })
    expect(items().find((x) => x.id === id)!.range).not.toBe(before.range)
    shape({ action: 'update', id, to: null })
    expect(get(id).ends).toEqual({ start: { id: a, site: 3 } })
    expect(() => shape({ action: 'update', id, to: { id: a } })).toThrow('two different')
    expect(() => shape({ action: 'update', id: a, to: { id: b } })).toThrow('are for lines')
  })

  it('groups, orders, aligns, duplicates and deletes, charts included', () => {
    const { call, shape, s, items } = setup()
    call('write_range', { range: 'A1:B3', values: [['x', 'y'], ['a', 1], ['b', 2]] })
    const chart = call('chart', { action: 'add', dataRange: 'A1:B3' }).id
    const a = shape({ action: 'add', preset: 'rect', at: 'B2' }).id, b = shape({ action: 'add', preset: 'rect', at: 'D8' }).id
    shape({ action: 'align', ids: [a, b], align: 'left' })
    expect(new Set(items().filter((x) => x.kind === 'shape').map((x) => String(x.range).slice(0, 1))).size).toBe(1)
    shape({ action: 'order', id: a, order: 'front' })
    expect(items().at(-1)!.id).toBe(a)
    const g = shape({ action: 'group', ids: [a, chart] }).id
    expect(items().find((x) => x.id === chart)).toMatchObject({ kind: 'chart', group: g })
    expect(shape({ action: 'ungroup', id: g }).ids).toHaveLength(2)
    expect(shape({ action: 'duplicate', ids: [a] }).ids).toHaveLength(1)
    shape({ action: 'delete', ids: [a, b, chart] })
    expect(s.props.charts).toHaveLength(0)
    expect(items()).toHaveLength(1)
  })

  it('makes form controls that work on their cells', () => {
    const { call, shape, s, get, items } = setup()
    call('write_range', { range: 'F1:F3', values: [['Red'], ['Green'], ['Blue']] })
    const list = shape({ action: 'add', control: 'comboBox', at: 'B2', data: { control: { range: 'F1:F3', cell: 'D1', selected: 2 } } }).id
    expect(get(list).control).toMatchObject({ type: 'comboBox', range: '$F$1:$F$3', cell: '$D$1' })
    expect(s.getValue(0, 3)).toBe(2)
    call('write_range', { range: 'D1', values: [[3]] })
    expect(items()[0]).toMatchObject({ kind: 'control comboBox', control: { selected: 3, cell: '$D$1' } })
    const spin = shape({ action: 'add', control: 'spinner', data: { control: { min: 5, max: 9, value: 50, cell: 'Sheet1!D2' } } }).id
    expect(s.getValue(1, 3)).toBe(9)
    expect(() => shape({ action: 'update', id: spin, data: { control: { range: 'A1:A3' } } })).toThrow('does not apply to a spinner')
    expect(() => shape({ action: 'update', id: spin, data: { text: 'Go' } })).toThrow('no caption')
    shape({ action: 'update', id: spin, data: { control: { cell: null } } })
    expect(get(spin).control).not.toHaveProperty('cell')
  })

  it('shows the text of a cell, and makes WordArt', () => {
    const { call, shape, get, items } = setup()
    call('write_range', { range: 'A1', values: [['From a cell']] })
    const { id } = shape({ action: 'add', preset: 'textBox', data: { textLink: 'A1' } })
    expect(get(id).textLink).toBe('Sheet1!$A$1')
    expect(items()[0].text).toBe('From a cell')
    expect(() => shape({ action: 'update', id, data: { text: 'Mine' } })).toThrow('write the cell')
    shape({ action: 'update', id, data: { textLink: null, text: { paras: [{ bullet: '•', runs: [{ text: 'One ' }, { text: 'two', bold: true }] }] } } })
    expect(items()[0].text).toBe('One two')
    const art = shape({ action: 'add', wordArt: 1, data: { text: 'Big' } }).id
    expect(get(art).text!.paras[0].runs[0]).toMatchObject({ text: 'Big', size: 54, color: 'accent1' })
  })

  it('refuses what it does not know, before anything changes', () => {
    const { wb, shape, s } = setup()
    for (const args of [{ action: 'add', preset: 'blob' }, { action: 'add', preset: 'rect', data: { colour: 'red' } }, { action: 'add', preset: 'rect', data: { fill: { color: 'red' } } }, { action: 'add', preset: 'rect', data: { link: { target: 'javascript:alert(1)' } } }, { action: 'add' }, { action: 'add', preset: 'rect', wordArt: 1 }, { action: 'add', preset: 'line', data: { fill: { color: 'accent1' } } }, { action: 'add', preset: 'rect', size: 5 }, { action: 'update', id: 'nope' }, { action: 'delete' }]) expect(() => shape(args), JSON.stringify(args)).toThrow()
    expect(s.props.shapes ?? []).toHaveLength(0)
    expect(wb.canUndo).toBe(false)
    expect(shape({ action: 'help' }).presets).toHaveProperty('Flowchart')
  })
})

describe('Claude checkbox tool', () => {
  it('inserts, ticks, lists and removes checkboxes', () => {
    const { call, s } = setup()
    call('write_range', { range: 'A2', values: [[true]] })
    call('checkbox', { action: 'insert', range: 'A1:A4' })
    expect([0, 1, 2, 3].map((r) => s.getValue(r, 0))).toEqual([false, true, false, false])
    expect(call('checkbox', { action: 'set', range: 'A1:B2', checked: true })).toMatchObject({ changed: 1 })
    expect(call('checkbox', { action: 'list', limit: 3 })).toMatchObject({ total: 4, nextOffset: 3, items: [{ cell: 'A1', checked: true }, { cell: 'A2', checked: true }, { cell: 'A3', checked: false }] })
    call('checkbox', { action: 'remove', range: 'A1:A4' })
    expect(call('checkbox', { action: 'list' })).toMatchObject({ total: 0 })
    expect(s.getValue(0, 0)).toBe(true)
    expect(() => call('checkbox', { action: 'set', range: 'A1' })).toThrow('checked is required')
  })
})

describe('Claude comment tool', () => {
  it('starts a thread, replies, edits, resolves and deletes', () => {
    const { call, s } = setup(), comment = (args: unknown) => call('comment', args)
    const first = comment({ action: 'add', range: 'B2', text: 'Is this right?' }), reply = comment({ action: 'reply', range: 'B2', text: 'Yes' })
    comment({ action: 'edit', range: 'B2', text: 'Is this correct?' }); comment({ action: 'edit', range: 'B2', id: reply.id, text: 'Yes, checked' })
    comment({ action: 'resolve', range: 'B2' })
    expect(() => comment({ action: 'reply', range: 'B2', text: 'More' })).toThrow('resolved')
    expect(comment({ action: 'list' })).toMatchObject({ total: 1, items: [{ cell: 'B2', kind: 'comment', id: first.id, author: 'Claude', text: 'Is this correct?', resolved: true, replies: [{ id: reply.id, text: 'Yes, checked' }] }] })
    comment({ action: 'reopen', range: 'B2' }); comment({ action: 'delete', range: 'B2', id: reply.id })
    expect([...s.comments.values()][0]).not.toHaveProperty('replies')
    // A note does not write over a thread.
    expect(() => comment({ range: 'B2', text: 'note' })).toThrow('reply to it')
    expect(() => comment({ range: 'B2' })).toThrow('reply to it')
    comment({ action: 'delete', range: 'B2' }); expect(s.comments.size).toBe(0)
  })

  it('keeps replies of one batch in order for Excel, which sorts them by time', () => {
    const { call, s } = setup(), args = (action: string, text: string) => ({ tool: 'comment', args: { action, range: 'A1', text } })
    call('apply_operations', { operations: [args('add', 'one'), args('reply', 'two'), args('reply', 'three')] })
    const c = [...s.comments.values()][0], times = [c, ...c.replies!].map((p) => Date.parse(p.date!))
    expect(times[1] - times[0]).toBeGreaterThanOrEqual(10)
    expect(times[2] - times[1]).toBeGreaterThanOrEqual(10)
  })

  it('writes, shows and converts notes', () => {
    const { call, s } = setup(), comment = (args: unknown) => call('comment', args)
    comment({ range: 'A1', text: 'One' }); comment({ action: 'note', range: 'A2', text: 'Two', author: 'Ada' })
    comment({ action: 'show_note' })
    expect([...s.comments.values()].every((c) => c.visible)).toBe(true)
    comment({ action: 'hide_note', range: 'A1' })
    expect(comment({ action: 'list', kind: 'note' }).items).toEqual([{ cell: 'A1', kind: 'note', author: 'Claude', text: 'One' }, { cell: 'A2', kind: 'note', author: 'Ada', text: 'Two', shown: true }])
    comment({ action: 'convert_note', range: 'A1:A9' })
    expect(comment({ action: 'list', kind: 'comment', limit: 1 })).toMatchObject({ total: 2, nextOffset: 1 })
    expect(() => comment({ action: 'convert_note', range: 'A1:A9' })).toThrow('no note')
    expect(call('get_workbook_overview').sheets).toMatchObject([{ comments: 2 }])
  })
})
