/** Modifying the Normal style: every cell without formatting of its own follows, in all it holds. */
import { describe, expect, it } from 'vitest'
import * as cmd from '.'
import { createEngine } from '../engine'
import { importXlsxFast } from '../io/fastImport'
import { exportXlsx, importXlsx } from '../io/xlsx'
import { parseRange } from '../model/address'
import type { CellStyle } from '../model/types'
import { Workbook } from '../model/workbook'

const R = (a: string) => parseRange(a)!
/** Files say "solid" and "not hidden" of cells that say nothing about it. */
const plain = (s: unknown): unknown => JSON.parse(JSON.stringify(s), (k, v) => ((k === 'pattern' && v === 'solid') || (k === 'hidden' && v === false) ? undefined : v))
const LOOK: CellStyle = { fill: { color: '#FFF2CC' }, font: { bold: true, color: '#1F4E79' }, alignment: { horizontal: 'center' }, numberFormat: '0.00', border: { bottom: { style: 'thin', color: '#AAAAAA' } }, protection: { locked: false } }

function book() {
  const wb = new Workbook()
  wb.engine = createEngine(wb)
  const s = wb.sheets[0]
  cmd.setRangeInputs(wb, s.id, { row: 0, col: 0 }, [['a', 1], ['b', 2], ['c', 3]])
  cmd.formatRange(wb, s.id, R('A2'), { fill: { color: '#FF0000' } })
  cmd.formatRange(wb, s.id, R('B2'), { numberFormat: '0%' })
  cmd.applyCellStyle(wb, s.id, [R('A3')], 'Good')
  const at = (a: string, w = wb) => { const r = R(a).start, x = w.sheets[0]; return w.styles.get(x.styleIdAt(r.row, r.col)) }
  return { wb, s, at }
}

describe('the Normal style', () => {
  it('changes unformatted cells, and formatted ones where they were Normal', () => {
    const { wb, at } = book(), before = [at('A1'), at('A2'), at('A3'), at('B2')]
    cmd.modifyCellStyle(wb, 'Normal', { style: LOOK })
    expect(at('A1')).toEqual(LOOK)
    expect(at('XFD1048576')).toEqual(LOOK)
    expect(at('A2')).toEqual({ ...LOOK, fill: { color: '#FF0000' } })
    expect(at('B2')).toEqual({ ...LOOK, numberFormat: '0%' })
    expect(at('A3')).toEqual(before[2])
    wb.undo()
    expect([at('A1'), at('A2'), at('A3'), at('B2')]).toEqual(before)
    wb.redo()
    expect(at('A1')).toEqual(LOOK)
    // Back to what it was at first.
    cmd.modifyCellStyle(wb, 'Normal', { style: {} })
    expect([at('A1'), at('A2'), at('A3'), at('B2'), wb.props.cellStyles]).toEqual([...before, undefined])
  })
  it('new formatting builds on it, and "no fill" is a format of its own', () => {
    const { wb, s, at } = book()
    cmd.modifyCellStyle(wb, 'Normal', { style: { fill: { color: '#FFF2CC' } } })
    cmd.formatRange(wb, s.id, R('B1'), { font: { italic: true } })
    expect(at('B1')).toEqual({ fill: { color: '#FFF2CC' }, font: { italic: true } })
    cmd.formatRange(wb, s.id, R('B3'), { fill: undefined })
    expect([at('B3'), at('C3')]).toEqual([{}, { fill: { color: '#FFF2CC' } }])
    cmd.clearRange(wb, s.id, R('B1:B3'), 'formats')
    expect([at('B1'), at('B3')]).toEqual([at('C3'), at('C3')])
    cmd.modifyCellStyle(wb, 'Normal', { style: {} })
    cmd.formatRange(wb, s.id, R('B1'), { font: { italic: true } })
    expect(at('B1')).toEqual({ font: { italic: true } })
  })
  it('keeps rows and columns as wide and high as before, counted in its font', () => {
    const { wb, s } = book()
    cmd.setColWidths(wb, s.id, 1, 1, 145)
    cmd.modifyCellStyle(wb, 'Normal', { style: { font: { name: 'Calibri', size: 22 } } })
    // 20 characters of 7 pixels are 20 of 15; a standard column is 8 digits and some, in steps of 8 pixels.
    expect([s.colWidth(1), s.colWidth(0), s.rowHeight(0)]).toEqual([305, 128, 38])
    const fresh = cmd.addSheet(wb)
    expect([fresh.props.defaultColWidth, fresh.props.defaultRowHeight]).toEqual([128, 38])
    wb.undo(); wb.undo()
    expect([s.colWidth(1), s.colWidth(0), s.rowHeight(0), wb.props.defaultFont.size]).toEqual([145, 64, 20, 11])
  })
  it('its protection cannot change under a protected sheet', () => {
    const { wb, s, at } = book()
    cmd.protectSheet(wb, s.id, [])
    expect(() => cmd.modifyCellStyle(wb, 'Normal', { style: { protection: { locked: false } } })).toThrow()
    expect(at('A1')).toEqual({})
  })
  for (const [name, load] of [['classic', importXlsx], ['fast', importXlsxFast]] as const)
    it(`survives in files (${name} import)`, async () => {
      const { wb, s, at } = book()
      cmd.modifyCellStyle(wb, 'Normal', { style: LOOK })
      cmd.formatRange(wb, s.id, R('B3'), { fill: undefined, font: undefined, alignment: undefined, numberFormat: undefined, border: undefined, protection: undefined })
      cmd.formatRange(wb, s.id, R('D1:D1048576'), { fill: { color: '#00FF00' } })
      cmd.applyCellStyle(wb, s.id, [R('D2')], 'Normal')
      const back = await load(await exportXlsx(wb))
      for (const a of ['A1', 'A2', 'B1', 'B2', 'B3', 'C9', 'D2', 'D3', 'XFD9']) expect([a, plain(at(a, back))]).toEqual([a, plain(at(a))])
      expect(at('B3', back)).toEqual({})
      expect(back.props.defaultFont).toEqual(wb.props.defaultFont)
      const again = await load(await exportXlsx(back))
      expect(plain([at('A1', again), at('B3', again), at('D3', again)])).toEqual([LOOK, {}, { ...LOOK, fill: { color: '#00FF00' } }])
    })
})
