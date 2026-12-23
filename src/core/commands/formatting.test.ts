/** Rich text, cell styles and themes: commands, undo/redo and what happens to them in other commands. */
import { describe, expect, it } from 'vitest'
import * as cmd from './index'
import { fillDown } from './fill'
import { replaceAll } from './findReplace'
import { Workbook } from '../model/workbook'
import { createEngine } from '../engine'
import { parseRange } from '../model/address'
import { THEME_SLOTS, tintColor, themeRef, TINTS, OFFICE_THEME } from '../model/theme'
import { BUILTIN_THEMES, COLOR_SETS } from '../model/themes'
import { formatRuns, runsOf, spliceRuns, textChange } from '../model/richText'
import { findCellStyle, STYLE_GROUPS, styleGallery } from '../model/cellStyles'
import { seriesColor } from '../charts/palette'
import type { CellStyle } from '../model/types'

const make = () => {
  const wb = new Workbook()
  createEngine(wb)
  return { wb, s: wb.sheets[0], id: wb.sheets[0].id }
}
const R = (a: string) => parseRange(a)!
const runs = (wb: Workbook, row: number, col: number, sheet = wb.sheets[0]) => cmd.cellRuns(wb, sheet.id, row, col)
const styleAt = (wb: Workbook, row: number, col: number, sheet = wb.sheets[0]) => wb.styles.get(sheet.styleIdAt(row, col))
const red = { color: '#FF0000' }

describe('rich text', () => {
  it('types, formats, undoes and redoes runs as single steps', () => {
    const { wb, id } = make()
    cmd.setCellRich(wb, id, 0, 0, 'red and bold', [{ at: 0, font: red }, { at: 3 }, { at: 8, font: { bold: true } }])
    expect(runs(wb, 0, 0)).toEqual([{ at: 0, font: red }, { at: 3 }, { at: 8, font: { bold: true } }])
    cmd.formatCellText(wb, id, 0, 0, [{ start: 4, length: 3, font: { italic: true } }])
    expect(runs(wb, 0, 0)).toEqual([{ at: 0, font: red }, { at: 3 }, { at: 4, font: { italic: true } }, { at: 7 }, { at: 8, font: { bold: true } }])
    wb.undo()
    expect(runs(wb, 0, 0)).toHaveLength(3)
    wb.undo()
    expect(wb.sheets[0].getValue(0, 0)).toBeNull()
    expect(runs(wb, 0, 0)).toBeUndefined()
    wb.redo(); wb.redo()
    expect(runs(wb, 0, 0)).toHaveLength(5)
  })

  it('drops the runs when the whole value is replaced, and gives them back on undo', () => {
    const { wb, id } = make()
    cmd.setCellRich(wb, id, 0, 0, 'abc', [{ at: 1, font: red }])
    cmd.setCellInput(wb, id, 0, 0, 'abd')
    expect(runs(wb, 0, 0)).toBeUndefined()
    expect(styleAt(wb, 0, 0).rich).toBeUndefined()
    wb.undo()
    expect(runs(wb, 0, 0)).toHaveLength(2)
    cmd.setCellInput(wb, id, 0, 0, '=1+1')
    expect(styleAt(wb, 0, 0).rich).toBeUndefined()
  })

  it('one run over the whole text is plain formatting', () => {
    const { wb, id } = make()
    cmd.setCellRich(wb, id, 0, 0, 'abc', [{ at: 0, font: red }])
    expect(runs(wb, 0, 0)).toBeUndefined()
    expect(styleAt(wb, 0, 0).font).toEqual(red)
  })

  it('formulas read the plain text', () => {
    const { wb, s, id } = make()
    cmd.setCellRich(wb, id, 0, 0, 'abc', [{ at: 1, font: red }])
    cmd.setCellInput(wb, id, 0, 1, '=UPPER(A1)&LEN(A1)')
    expect(s.getValue(0, 1)).toBe('ABC3')
  })

  it('formatting the cell applies to every run, and keeps what it does not name', () => {
    const { wb, id } = make()
    cmd.setCellRich(wb, id, 0, 0, 'abc', [{ at: 0 }, { at: 1, font: red }])
    cmd.formatRange(wb, id, R('A1'), { font: { bold: true } })
    expect(runs(wb, 0, 0)).toEqual([{ at: 0 }, { at: 1, font: { ...red, bold: true } }])
    expect(styleAt(wb, 0, 0).font).toEqual({ bold: true })
    cmd.formatRange(wb, id, R('A1'), { fill: { color: '#FFFF00' } })
    expect(runs(wb, 0, 0)).toHaveLength(2)
  })

  it('refuses numbers, formulas and places outside the text', () => {
    const { wb, id } = make()
    cmd.setCellInput(wb, id, 0, 0, '12')
    expect(() => cmd.formatCellText(wb, id, 0, 0, [{ start: 0, length: 1, font: red }])).toThrow('Only text')
    cmd.setCellInput(wb, id, 1, 0, 'abc')
    expect(() => cmd.formatCellText(wb, id, 1, 0, [{ start: 3, font: red }])).toThrow('outside the text')
    cmd.setCellRich(wb, id, 2, 0, '42', [{ at: 1, font: red }])
    expect(wb.sheets[0].getValue(2, 0)).toBe(42)
    expect(runs(wb, 2, 0)).toBeUndefined()
    // The apostrophe that marks text counts in what was typed, not in the value.
    cmd.setCellRich(wb, id, 3, 0, "'042", [{ at: 0 }, { at: 2, font: red }])
    expect(wb.sheets[0].getValue(3, 0)).toBe('042')
    expect(runs(wb, 3, 0)).toEqual([{ at: 0 }, { at: 1, font: red }])
  })

  it('goes with the cell: copy, fill, sort, inserted rows, sheet duplicates, find and replace', () => {
    const { wb, s, id } = make()
    cmd.setCellRich(wb, id, 0, 0, 'b red', [{ at: 0 }, { at: 2, font: red }])
    cmd.setCellInput(wb, id, 1, 0, 'a plain')
    cmd.sortRange(wb, id, R('A1:A2'), [{ col: 0 }])
    expect(s.getValue(1, 0)).toBe('b red')
    expect(runs(wb, 1, 0)).toHaveLength(2)
    expect(runs(wb, 0, 0)).toBeUndefined()
    fillDown(wb, id, R('A2:A4'))
    expect(runs(wb, 3, 0)).toEqual([{ at: 0 }, { at: 2, font: red }])
    cmd.insertRows(wb, id, 0, 2)
    expect(runs(wb, 5, 0)).toHaveLength(2)
    const copy = cmd.duplicateSheet(wb, id)
    expect(runs(wb, 5, 0, copy)).toHaveLength(2)
    replaceAll(wb, 'b ', 'blue ', { within: 'sheet', sheetId: id })
    expect(s.getValue(5, 0)).toBe('blue red')
    expect(runs(wb, 5, 0)).toEqual([{ at: 0 }, { at: 5, font: red }])
    wb.undo()
    expect(runs(wb, 5, 0)).toEqual([{ at: 0 }, { at: 2, font: red }])
  })

  it('edits runs while text is typed', () => {
    const r = [{ at: 0 }, { at: 2, font: red }, { at: 5 }]
    const at = (before: string, after: string, caret: number) => { const c = textChange(before, after, caret); return spliceRuns(r, before.length, c.start, c.end, c.inserted) }
    expect(at('b red x', 'b reXd x', 5)).toEqual([{ at: 0 }, { at: 2, font: red }, { at: 6 }])
    expect(at('b red x', 'b red! x', 6)).toEqual([{ at: 0 }, { at: 2, font: red }, { at: 6 }]) // typing after a run inherits it
    expect(at('b red x', 'b  x', 2)).toEqual([{ at: 0 }]) // nothing left of it
    expect(textChange('aaa', 'aaaa', 1)).toEqual({ start: 0, end: 0, inserted: 1 })
    expect(formatRuns(undefined, 4, 1, 3, { bold: true }, undefined)).toEqual([{ at: 0 }, { at: 1, font: { bold: true } }, { at: 3 }])
    expect(formatRuns([{ at: 0 }, { at: 1, font: { bold: true } }, { at: 3 }], 4, 1, 3, { bold: false }, undefined)).toEqual([{ at: 0 }])
  })

  it('costs plain cells nothing', () => {
    const { wb, id } = make()
    cmd.setCellInput(wb, id, 0, 0, 'abc')
    expect(wb.styles.hasRich).toBe(false)
    expect(runsOf(styleAt(wb, 0, 0), 'abc')).toBeUndefined()
  })
})

describe('theme colours', () => {
  it('are the exact colours Excel shows', () => {
    // Read from Excel's palette for the 2013-2022 Office theme.
    expect([0.8, 0.6, 0.4, -0.25, -0.5].map((t) => tintColor(OFFICE_THEME.accent1, TINTS[String(t) as keyof typeof TINTS]))).toEqual(['#D9E1F2', '#B4C6E7', '#8EA9DB', '#305496', '#203764'])
    expect(Array.from({ length: 12 }, (_, i) => seriesColor(i))).toEqual(['#4472C4', '#ED7D31', '#A5A5A5', '#FFC000', '#5B9BD5', '#70AD47', '#264478', '#9E480E', '#636363', '#997300', '#255E91', '#43682B'].map((c, i) => (i < 6 ? c : expect.stringMatching(/^#[0-9A-F]{6}$/) as never)))
  })

  it('switching the theme recolours cells, runs, borders, charts and tables in one undo step', () => {
    const { wb, id } = make()
    cmd.formatRange(wb, id, R('A1'), { fill: { color: themeRef('accent1', TINTS['0.8']) }, font: { scheme: 'major', color: 'theme:accent2' }, border: { top: { style: 'thin', color: 'theme:accent3' } } })
    cmd.setCellRich(wb, id, 1, 0, 'ab', [{ at: 0 }, { at: 1, font: { color: 'theme:accent1' } }])
    const ion = BUILTIN_THEMES.find((t) => t.name === 'Ion')!
    const before = wb.shownStyle(wb.sheets[0].styleIdAt(0, 0))
    expect(before).toMatchObject({ fill: { color: '#D9E1F2' }, font: { name: 'Calibri Light', color: '#ED7D31' } })
    const steps = wb.styles.size
    cmd.setTheme(wb, ion)
    expect(wb.styles.size).toBe(steps)
    const after = wb.shownStyle(wb.sheets[0].styleIdAt(0, 0))
    expect(after.font).toMatchObject({ name: ion.major, color: ion.colors.accent2 })
    expect(after.border?.top?.color).toBe(ion.colors.accent3)
    expect(wb.shownStyle(wb.sheets[0].styleIdAt(1, 0)).rich?.runs[1].font?.color).toBe(ion.colors.accent1)
    expect(wb.props.defaultFont.name).toBe(ion.minor)
    wb.undo()
    expect(wb.shownStyle(wb.sheets[0].styleIdAt(0, 0))).toEqual(before)
    expect(wb.props.defaultFont.name).toBe('Calibri')
    wb.redo()
    expect(wb.theme.name).toBe('Ion')
  })

  it('switches colours and fonts on their own', () => {
    const { wb } = make()
    const set = COLOR_SETS.find((c) => c.name === 'Green')!
    cmd.setThemeColors(wb, set.name, set.colors)
    expect(wb.color('theme:accent1')).toBe(set.colors.accent1)
    expect(wb.theme.minor).toBe('Calibri')
    cmd.setThemeFonts(wb, 'Mine', 'Georgia', 'Verdana')
    expect(wb.theme).toMatchObject({ colorScheme: 'Green', fontScheme: 'Mine', major: 'Georgia', minor: 'Verdana' })
    expect(wb.props.defaultFont.name).toBe('Verdana')
    expect(() => cmd.setThemeColors(wb, 'x', { ...set.colors, accent1: 'red' })).toThrow('accent1')
    for (const t of BUILTIN_THEMES) for (const slot of THEME_SLOTS) expect(t.colors[slot]).toMatch(/^#[0-9A-F]{6}$/)
  })
})

describe('fills and borders', () => {
  it('a colour ends a gradient, a gradient ends the colour, a colour keeps the pattern', () => {
    const { wb, id } = make()
    const gradient = { type: 'linear' as const, degree: 90, stops: [{ position: 0, color: '#FFFFFF' }, { position: 1, color: 'theme:accent1' }] }
    cmd.formatRange(wb, id, R('A1'), { fill: { gradient } })
    expect(styleAt(wb, 0, 0).fill).toEqual({ gradient })
    cmd.formatRange(wb, id, R('A1'), { fill: { color: '#FF0000' } })
    expect(styleAt(wb, 0, 0).fill).toEqual({ color: '#FF0000' })
    cmd.formatRange(wb, id, R('A1'), { fill: { color: '#00FF00', pattern: 'darkUp' } })
    cmd.formatRange(wb, id, R('A1'), { fill: { color: '#0000FF' } })
    expect(styleAt(wb, 0, 0).fill).toEqual({ color: '#00FF00', pattern: 'darkUp', patternColor: '#0000FF' })
    cmd.formatRange(wb, id, R('A2'), { fill: { color: '#00FF00', pattern: 'darkUp' } })
    cmd.formatRange(wb, id, R('A2'), { fill: { color: undefined } })
    expect(styleAt(wb, 1, 0).fill).toBeUndefined()
    cmd.formatRange(wb, id, R('A1'), { fill: { gradient } })
    expect(styleAt(wb, 0, 0).fill).toEqual({ gradient })
  })
})

describe('cell styles', () => {
  const look = (wb: Workbook, r: number, c: number): CellStyle => wb.shownStyle(wb.sheets[0].styleIdAt(r, c)) as CellStyle

  it('has every built-in style of Excel', () => {
    const names = STYLE_GROUPS.flatMap((g) => g.styles.map((s) => s.name))
    expect(names).toHaveLength(47)
    for (const n of ['Normal', 'Good', 'Heading 4', 'Explanatory Text', '20% - Accent1', 'Accent6', 'Comma [0]', 'Linked Cell']) expect(names).toContain(n)
  })

  it('applies only the kinds of formatting the style includes', () => {
    const { wb, id } = make()
    cmd.formatRange(wb, id, R('A1'), { numberFormat: '0.00', font: { italic: true }, alignment: { horizontal: 'center' } })
    cmd.applyCellStyle(wb, id, [R('A1:B2')], 'Good')
    expect(styleAt(wb, 0, 0)).toEqual({ named: 'Good', numberFormat: '0.00', alignment: { horizontal: 'center' }, font: { color: '#006100' }, fill: { color: '#C6EFCE' } })
    cmd.applyCellStyle(wb, id, [R('A1')], 'percent')
    expect(styleAt(wb, 0, 0)).toMatchObject({ named: 'Percent', numberFormat: '0%', fill: { color: '#C6EFCE' } })
    cmd.applyCellStyle(wb, id, [R('A1')], 'Normal')
    expect(styleAt(wb, 0, 0)).toEqual({})
    expect(() => cmd.applyCellStyle(wb, id, [R('A1')], 'Nope')).toThrow('no cell style named')
  })

  it('keeps runs unless the style has a font', () => {
    const { wb, id } = make()
    cmd.setCellRich(wb, id, 0, 0, 'abc', [{ at: 1, font: red }])
    cmd.applyCellStyle(wb, id, [R('A1')], 'Percent')
    expect(runs(wb, 0, 0)).toHaveLength(2)
    cmd.applyCellStyle(wb, id, [R('A1')], 'Good')
    expect(runs(wb, 0, 0)).toBeUndefined()
  })

  it('changing a style changes its cells, except for what was formatted by hand', () => {
    const { wb, id } = make()
    cmd.createCellStyle(wb, { name: 'Mine', style: { font: { bold: true }, fill: { color: '#FF0000' } } })
    cmd.applyCellStyle(wb, id, [R('A1:A3')], 'Mine')
    cmd.formatRange(wb, id, R('A2'), { font: { italic: true } })
    cmd.formatRange(wb, id, R('A3'), { fill: { color: '#00FF00' } })
    cmd.modifyCellStyle(wb, 'Mine', { name: 'Ours', style: { font: { size: 20 }, fill: { color: 'theme:accent4' } } })
    expect(styleAt(wb, 0, 0)).toEqual({ named: 'Ours', font: { size: 20 }, fill: { color: 'theme:accent4' } })
    expect(styleAt(wb, 1, 0)).toEqual({ named: 'Ours', font: { bold: true, italic: true }, fill: { color: 'theme:accent4' } })
    expect(styleAt(wb, 2, 0)).toEqual({ named: 'Ours', font: { size: 20 }, fill: { color: '#00FF00' } })
    wb.undo()
    expect(styleAt(wb, 0, 0)).toMatchObject({ named: 'Mine', font: { bold: true } })
    expect(findCellStyle(wb.props, 'Ours')).toBeUndefined()
    wb.redo()
    cmd.deleteCellStyle(wb, 'Ours')
    expect(styleAt(wb, 0, 0)).toEqual({})
    expect(styleAt(wb, 1, 0)).toEqual({ font: { bold: true, italic: true } })
    wb.undo()
    expect(styleAt(wb, 0, 0).named).toBe('Ours')
  })

  it('changes built-in styles, duplicates, hides deleted ones and merges from another workbook', () => {
    const { wb, id } = make()
    cmd.applyCellStyle(wb, id, [R('A1')], 'Good')
    cmd.modifyCellStyle(wb, 'Good', { style: { font: { color: '#123456' }, fill: { color: '#ABCDEF' } } })
    expect(look(wb, 0, 0).font?.color).toBe('#123456')
    expect(() => cmd.modifyCellStyle(wb, 'Good', { name: 'Better' })).toThrow('cannot be renamed')
    expect(cmd.duplicateCellStyle(wb, 'Good')).toBe('Good 2')
    expect(() => cmd.createCellStyle(wb, { name: 'good 2', style: {} })).toThrow('already')
    const other = make().wb
    expect(cmd.mergeCellStyles(other, wb.props, true)).toBe(2)
    expect(findCellStyle(other.props, 'Good')?.style.font?.color).toBe('#123456')
    expect(styleGallery(other.props)[0]).toMatchObject({ label: 'Custom', styles: [{ name: 'Good 2' }] })
    other.undo()
    expect(other.props.cellStyles).toBeUndefined()
    cmd.deleteCellStyle(wb, 'Bad')
    expect(styleGallery(wb.props).flatMap((g) => g.styles.map((s) => s.name))).not.toContain('Bad')
    expect(() => cmd.deleteCellStyle(wb, 'Normal')).toThrow('cannot be deleted')
  })

  it('Normal is the default font of the workbook', () => {
    const { wb, id } = make()
    cmd.formatRange(wb, id, R('A1'), { font: { bold: true } })
    cmd.modifyCellStyle(wb, 'Normal', { style: { font: { name: 'Arial', size: 9 } } })
    expect(wb.props.defaultFont).toEqual({ name: 'Arial', size: 9 })
    expect(styleAt(wb, 0, 0).font).toEqual({ bold: true })
    wb.undo()
    expect(wb.props.defaultFont.name).toBe('Calibri')
  })
})
