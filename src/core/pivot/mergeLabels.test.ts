/** "Merge and center cells with labels": the merged cells are those Excel made of the same reports. */
import { describe, expect, it } from 'vitest'
import * as cmd from '../commands'
import { createEngine } from '../engine'
import { exportXlsx, importXlsx } from '../io/xlsx'
import { importXlsxFast } from '../io/fastImport'
import { formatRange, parseRange } from '../model/address'
import { Workbook } from '../model/workbook'
import type { PivotAxisField, PivotDef } from './types'

const R = (a: string) => parseRange(a)!
const F = (...f: (string | PivotAxisField)[]) => f.map((x) => (typeof x === 'string' ? { field: x } : x))
const Q = { field: 'Qty', agg: 'sum' as const }, P = { field: 'Price', agg: 'sum' as const }

function report(patch: Partial<PivotDef>, options: PivotDef['options'] = { mergeLabels: true }) {
  const wb = new Workbook()
  wb.engine = createEngine(wb)
  const s = wb.sheets[0], rows: (string | number)[][] = [['Region', 'City', 'Kind', 'Year', 'Half', 'Qty', 'Price']]
  for (const [r, c] of [['North', 'Oslo'], ['North', 'Bergen'], ['South', 'Rome']]) for (const k of ['a', 'b']) for (const y of [2024, 2025]) for (const h of ['H1', 'H2']) rows.push([r, c, k, y, h, rows.length, rows.length * 2])
  cmd.setRangeInputs(wb, s.id, { row: 0, col: 0 }, rows)
  const { rows: r, cols, values, ...rest } = patch
  const at = cmd.createPivot(wb, { source: { sheetId: s.id, range: R('A1:G25') }, newSheet: true, style: 'PivotStyleLight16', rows: r ?? F('Region', 'City', 'Kind'), cols: cols ?? F('Year', 'Half'), values: values ?? [Q] })
  cmd.updatePivot(wb, at.sheetId, at.pivot.id, { layout: 'tabular', ...rest, options })
  const sheet = wb.getSheet(at.sheetId)!
  return { wb, sheet, id: at.pivot.id, merges: (x = sheet) => x.props.merges.map(formatRange).sort() }
}
const list = (s: string) => s.split(' ').sort()

describe('merged labels of PivotTables', () => {
  it('tabular form: items over their lines, totals and closed groups up to the values', () => {
    expect(report({ rows: F({ field: 'Region', collapsed: ['North'] }, 'City', 'Kind'), cols: F({ field: 'Year', collapsed: ['2024'] }, 'Half') }).merges())
      .toEqual(list('D4:D5 E4:F4 G4:G5 H4:H5 A6:C6 A7:A9 B7:B8 B9:C9 A10:C10 A11:C11'))
  })
  it('blank lines after items', () => {
    expect(report({ rows: F({ field: 'Region', blankRow: true }, { field: 'City', blankRow: true }, 'Kind') }).merges())
      .toEqual(list('D4:E4 F4:F5 G4:H4 I4:I5 J4:J5 A6:A13 B6:B7 B8:C8 B9:C9 B10:B11 B12:C12 B13:C13 A14:C14 A15:C15 A16:A19 B16:B17 B18:C18 B19:C19 A20:C20 A21:C21 A22:C22'))
  })
  it('several values beside each other', () => {
    expect(report({ rows: F('Region', 'City'), cols: F('Year'), values: [Q, P] }).merges()).toEqual(list('C4:D4 E4:F4 G4:G5 H4:H5 A6:A7 A8:B8 A10:B10 A11:B11'))
    expect(report({ rows: F('Region', 'City'), values: [Q, P] }).merges()).toEqual(list('C4:F4 G4:G6 H4:H6 I4:L4 M4:M6 N4:N6 O4:O6 P4:P6 C5:D5 E5:F5 I5:J5 K5:L5 A7:A8 A9:B9 A11:B11 A12:B12'))
  })
  it('outline, compact and mixed form: only the column labels', () => {
    const columns = list('D4:E4 F4:F5 G4:H4 I4:I5 J4:J5')
    expect(report({ layout: 'outline' }).merges()).toEqual(columns)
    expect(report({ rows: F('Region', { field: 'City', layout: 'outline' }, 'Kind') }).merges()).toEqual(columns)
    expect(report({ layout: 'compact' }).merges()).toEqual(list('B4:C4 D4:D5 E4:F4 G4:G5 H4:H5'))
  })
  it('centers the labels, and takes all of it back when switched off, undone or deleted', () => {
    const { wb, sheet, id, merges } = report({}), align = (a: string) => wb.styles.get(sheet.styleIdAt(R(a).start.row, R(a).start.col)).alignment
    expect([align('A6'), align('C6'), align('D5'), align('D6')]).toEqual([{ horizontal: 'center', vertical: 'middle' }, { horizontal: 'center', vertical: 'middle' }, { horizontal: 'center', vertical: 'middle' }, undefined])
    const on = merges()
    cmd.updatePivot(wb, sheet.id, id, { options: {} })
    expect([merges(), align('A6'), align('D5')]).toEqual([[], undefined, undefined])
    wb.undo()
    expect(merges()).toEqual(on)
    cmd.refreshPivot(wb, sheet.id, id)
    expect(merges()).toEqual(on)
    cmd.deletePivot(wb, sheet.id, id)
    expect(merges()).toEqual([])
  })
  for (const [name, load] of [['classic', importXlsx], ['fast', importXlsxFast]] as const)
    it(`is kept in files (${name} import) and goes on after a change there`, async () => {
      const { wb, sheet, merges } = report({}), back = await load(await exportXlsx(wb)), s = back.getSheetByName(sheet.name)!
      expect(merges(s)).toEqual(merges())
      const p = s.props.pivots![0]
      expect(p.options?.mergeLabels).toBe(true)
      cmd.updatePivot(back, s.id, p.id, { rows: F('Region', 'City') })
      expect(merges(s)).toEqual(list('C4:D4 E4:E5 F4:G4 H4:H5 I4:I5 A6:A7 A8:B8 A10:B10 A11:B11'))
      cmd.updatePivot(back, s.id, p.id, { options: {} })
      expect(merges(s)).toEqual([])
    })
})
