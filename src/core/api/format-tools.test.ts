import { describe, expect, it } from 'vitest'
import { Workbook } from '../model/workbook'
import { setCellInput } from '../commands'
import { createEngine } from '../engine'
import { parseAddress } from '../model/address'
import { BUILTIN_THEMES, COLOR_SETS, FONT_PAIRS } from '../model/themes'
import { executeTool, type ToolContext } from './index'

function setup(cells: Record<string, string> = {}) {
  const wb = new Workbook()
  createEngine(wb)
  const a = { row: 0, col: 0 }, s = wb.sheets[0]
  const ctx: ToolContext = {
    wb, activeSheetId: s.id, selection: { active: a, ranges: [{ start: a, end: a }] }, dirty: true,
    setActiveSheet: (id) => { ctx.activeSheetId = id }, setSelection: (x) => { ctx.selection = x }, replaceWorkbook: (w) => { ctx.wb = w }
  }
  const at = (ref: string) => parseAddress(ref)!
  for (const [ref, raw] of Object.entries(cells)) setCellInput(wb, s.id, at(ref).row, at(ref).col, raw)
  const call = (name: string, args: unknown = {}) => executeTool(ctx, name, args) as Record<string, any>
  return {
    wb, s, call,
    value: (ref: string) => s.getValue(at(ref).row, at(ref).col),
    style: (ref: string) => wb.styles.get(s.styleIdAt(at(ref).row, at(ref).col)),
    runs: (ref: string) => call('rich_text', { action: 'list', range: ref }).items[0]?.runs as { text: string; font?: object }[] | undefined
  }
}

describe('rich_text tool', () => {
  it('writes runs into a cell as one undo step, also over a formula or a text-formatted cell', () => {
    const { wb, call, value, runs } = setup({ A1: '=1+1' })
    call('rich_text', { action: 'set', range: 'A1', runs: [{ text: 'H' }, { text: '2', font: { vertAlign: 'subscript' } }, { text: 'O' }] })
    expect(value('A1')).toBe('H2O')
    expect(runs('A1')).toEqual([{ text: 'H' }, { text: '2', font: { vertAlign: 'subscript' } }, { text: 'O' }])
    wb.undo()
    expect(value('A1')).toBe(2)
    wb.redo()
    expect(runs('A1')).toHaveLength(3)
    call('format_range', { range: 'B1', style: { numberFormat: '@' } })
    call('rich_text', { action: 'set', range: 'B1', runs: [{ text: '=1' }, { text: '+2', font: { color: 'theme:accent1:0.4' } }] })
    expect(value('B1')).toBe('=1+2')
    expect(runs('B1')).toEqual([{ text: '=1' }, { text: '+2', font: { color: 'theme:accent1:0.4' } }])
    call('write_range', { range: 'A1', values: [['plain']] })
    expect(runs('A1')).toBeUndefined()
  })

  it('formats matches in many cells, by occurrence or by position, and clears again', () => {
    const { call, style, runs } = setup({ A1: 'cat and cat', A2: 'dog', A3: 'the cat', A4: '12' })
    expect(call('rich_text', { action: 'format', range: 'A1:A4', parts: [{ match: 'cat', font: { bold: true } }] }).message).toContain('2 cell')
    expect(runs('A1')!.map((r) => [r.text, !!r.font])).toEqual([['cat', true], [' and ', false], ['cat', true]])
    expect(style('A2')).toEqual({})
    call('rich_text', { action: 'clear', range: 'A1' })
    expect(runs('A1')).toBeUndefined()
    call('rich_text', { action: 'format', range: 'A1', parts: [{ match: 'cat', occurrence: 2, font: { italic: true } }, { start: 1, length: 1, font: { size: 20 } }] })
    expect(runs('A1')).toEqual([{ text: 'c', font: { size: 20 } }, { text: 'at and ' }, { text: 'cat', font: { italic: true } }])
  })

  it('refuses numbers, missing parts, unknown pieces and several cells at once', () => {
    const { wb, call } = setup({ A1: '12', A2: 'text' })
    const label = wb.undoLabel
    expect(() => call('rich_text', { action: 'format', range: 'A1', parts: [{ match: '1', font: { bold: true } }] })).toThrow('text constants')
    expect(() => call('rich_text', { action: 'format', range: 'A2', parts: [{ match: 'zzz', font: { bold: true } }] })).toThrow('No text')
    expect(() => call('rich_text', { action: 'format', range: 'A2', parts: [{ font: { bold: true } }] })).toThrow('either match or start')
    expect(() => call('rich_text', { action: 'set', range: 'A1:B1', runs: [{ text: 'x' }] })).toThrow('one cell')
    expect(() => call('rich_text', { action: 'set', range: 'A1' })).toThrow('runs is required')
    expect(wb.undoLabel).toBe(label)
  })

  it('shows runs, not their storage, in read_range', () => {
    const { call } = setup({ A1: 'ab' })
    call('rich_text', { action: 'format', range: 'A1', parts: [{ start: 2, font: { bold: true } }] })
    const { style } = call('read_range', { range: 'A1', formats: true }).grid[0][0]
    expect(style).toEqual({ runs: [{ text: 'a' }, { text: 'b', font: { bold: true } }] })
  })
})

describe('colours, fills and borders', () => {
  it('takes theme colours, gradients, patterns and diagonals', () => {
    const { wb, call, style } = setup()
    const fill = { gradient: { type: 'linear', degree: 90, stops: [{ position: 0, color: '#FFFFFF' }, { position: 1, color: 'theme:accent1' }] } }
    call('format_range', { range: 'A1', style: { font: { color: 'theme:dk2', scheme: 'major' }, fill, border: { diagonal: { style: 'thin', color: 'theme:accent2:-0.25' }, diagonalUp: true, diagonalDown: true } } })
    expect(style('A1')).toMatchObject({ font: { color: 'theme:dk2', scheme: 'major' }, fill, border: { diagonalUp: true, diagonalDown: true } })
    expect(wb.shownStyle(wb.sheets[0].styleIdAt(0, 0)).font?.color).toBe(wb.theme.colors.dk2)
    call('format_range', { range: 'A2', style: { fill: { pattern: 'darkGrid', color: '#FF0000', patternColor: 'theme:lt2' } } })
    expect(style('A2').fill).toEqual({ pattern: 'darkGrid', color: '#FF0000', patternColor: 'theme:lt2' })
    for (const color of ['red', '#12345', 'theme:accent7', 'theme:accent1:2', 'javascript:1']) expect(() => call('format_range', { range: 'A1', style: { font: { color } } }), color).toThrow()
    expect(() => call('format_range', { range: 'A1', style: { fill: { pattern: 'dots' } } })).toThrow()
  })

  it('sorts and filters by the colour a theme colour shows', () => {
    const { s, call } = setup({ A1: 'h', A2: 'a', A3: 'b', A4: 'c' })
    call('format_range', { range: 'A4', style: { fill: { color: 'theme:accent1' } } })
    call('sort_range', { range: 'A1:A4', keys: [{ column: 'A', by: 'cellColor', color: 'theme:accent1' }] })
    expect(s.getValue(1, 0)).toBe('c')
    call('set_autofilter', { range: 'A1:A4', columns: { A: { color: { by: 'cell', color: 'theme:accent1' } } } })
    expect([1, 2, 3].map((r) => s.hiddenRows.has(r))).toEqual([false, true, true])
  })
})

describe('cell_style tool', () => {
  it('applies, creates, changes, duplicates and deletes styles', () => {
    const { wb, call, style } = setup({ A1: 'x' })
    expect(JSON.stringify(call('cell_style', { action: 'list' }).items)).toContain('"Good"')
    call('cell_style', { action: 'apply', name: 'good', range: 'A1:A2' })
    expect(style('A2')).toMatchObject({ named: 'Good', fill: { color: '#C6EFCE' } })
    call('cell_style', { action: 'create', name: 'Mine', style: { font: { bold: true }, fill: { color: 'theme:accent3' } }, parts: ['font', 'fill'] })
    call('cell_style', { action: 'apply', name: 'Mine', range: 'B1' })
    call('cell_style', { action: 'update', name: 'Mine', style: { font: { italic: true }, fill: { color: 'theme:accent4' } }, newName: 'Ours' })
    expect(style('B1')).toMatchObject({ named: 'Ours', font: { italic: true }, fill: { color: 'theme:accent4' } })
    wb.undo()
    expect(style('B1')).toMatchObject({ named: 'Mine', font: { bold: true } })
    wb.redo()
    expect(call('cell_style', { action: 'duplicate', name: 'Ours' }).name).toBe('Ours 2')
    call('cell_style', { action: 'delete', name: 'Ours' })
    expect(style('B1').named).toBeUndefined()
    expect(style('B1').fill).toBeUndefined()
    call('format_range', { range: 'C1', style: { font: { strike: true } } })
    call('cell_style', { action: 'create', name: 'From cell', range: 'C1' })
    call('cell_style', { action: 'apply', name: 'From cell', range: 'C2' })
    expect(style('C2').font?.strike).toBe(true)
  })

  it('explains what is wrong', () => {
    const { call } = setup()
    expect(() => call('cell_style', { action: 'apply', name: 'Nope', range: 'A1' })).toThrow('Use action "list"')
    expect(() => call('cell_style', { action: 'apply', range: 'A1' })).toThrow('name is required')
    expect(() => call('cell_style', { action: 'create', name: 'Good', style: {} })).toThrow('already')
    expect(() => call('cell_style', { action: 'create', name: 'New' })).toThrow('style or range')
    expect(() => call('cell_style', { action: 'update', name: 'Good' })).toThrow('required')
    expect(() => call('cell_style', { action: 'delete', name: 'Normal' })).toThrow('cannot be deleted')
  })
})

describe('theme tool', () => {
  it('switches theme, colours and fonts in one undo step without touching cells', () => {
    const { wb, call, style, s } = setup({ A1: 'x' })
    call('format_range', { range: 'A1', style: { font: { color: 'theme:accent1' } } })
    const was = wb.theme, before = style('A1')
    const list = call('theme', { action: 'list' })
    expect(list.themes).toEqual(BUILTIN_THEMES.map((t) => t.name))
    call('theme', { action: 'set', theme: BUILTIN_THEMES[2].name, colors: { accent1: '#123456' }, fonts: FONT_PAIRS[3].name })
    expect(wb.theme).toMatchObject({ name: BUILTIN_THEMES[2].name, major: FONT_PAIRS[3].major, colors: { ...BUILTIN_THEMES[2].colors, accent1: '#123456' } })
    expect(style('A1')).toBe(before)
    expect(wb.shownStyle(s.styleIdAt(0, 0)).font?.color).toBe('#123456')
    wb.undo()
    expect(wb.theme).toEqual(was)
    call('theme', { action: 'set', colors: COLOR_SETS[1].name.toUpperCase(), fonts: { major: 'Georgia', minor: 'Verdana' } })
    expect(wb.theme).toMatchObject({ colors: COLOR_SETS[1].colors, major: 'Georgia', minor: 'Verdana' })
    expect(() => call('theme', { action: 'set', theme: 'Nope' })).toThrow('Available')
    expect(() => call('theme', { action: 'set', colors: { accent1: 'red' } })).toThrow()
    expect(() => call('theme', { action: 'set' })).toThrow('required')
  })

  it('works inside apply_operations', () => {
    const { wb, call, style } = setup()
    const undo = wb.undoLabel
    call('apply_operations', { operations: [
      { tool: 'rich_text', args: { action: 'set', range: 'A1', runs: [{ text: 'a' }, { text: 'b', font: { bold: true } }] } },
      { tool: 'cell_style', args: { action: 'apply', name: 'Percent', range: 'A2' } },
      { tool: 'theme', args: { action: 'set', theme: BUILTIN_THEMES[1].name } }
    ] })
    expect(style('A2').named).toBe('Percent')
    wb.undo()
    expect(wb.undoLabel).toBe(undo)
    expect(style('A2')).toEqual({})
  })
})
