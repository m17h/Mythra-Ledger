/** Go To Special, Paste Special, Advanced Filter and names: results as the installed Excel gives them. */
import { describe, expect, it } from 'vitest'
import * as cmd from '.'
import { createEngine } from '../engine'
import { formatRange, parseAddress, parseRange } from '../model/address'
import { rowIsFiltered } from '../model/tables'
import { isError, type CellValue } from '../model/types'
import { Workbook } from '../model/workbook'
import { applyAutoFilter } from './filter'
import { addShape, groupObjects } from './objects'

const R = (a: string) => parseRange(a)!
const A = (a: string) => parseAddress(a)!

function book(rows: (string | number | null)[][] = [], at = 'A1') {
  const wb = new Workbook()
  createEngine(wb)
  const s = wb.sheets[0]
  put(wb, s.id, at, rows)
  return { wb, s }
}
function put(wb: Workbook, id: string, at: string, rows: (string | number | null)[][]) {
  rows.forEach((r, i) => r.forEach((v, j) => { if (v !== null && v !== '') cmd.setCellInput(wb, id, A(at).row + i, A(at).col + j, String(v)) }))
}
const show = (v: CellValue) => (isError(v) ? v.code : v)
const formulaOrValue = (wb: Workbook, id: string, a: string) => {
  const c = wb.getSheet(id)!.getCell(A(a).row, A(a).col)
  return c?.formula !== undefined ? '=' + c.formula : show(c?.value ?? null)
}
const col = (wb: Workbook, id: string, c: string, from: number, to: number) => Array.from({ length: to - from + 1 }, (_, i) => formulaOrValue(wb, id, `${c}${from + i}`))

/** The document as a string, to compare states around undo and redo. */
const state = (wb: Workbook) => JSON.stringify([wb.names, wb.sheets.map((s) => {
  const { zoom: _z, ...props } = s.props
  return [props, [...s.cells].map(([k, c]) => [k, c.formula ?? c.value, wb.styles.get(c.styleId)]).sort((a, b) => (a[0] as number) - (b[0] as number)), [...s.hiddenRows].sort((a, b) => a - b), [...s.colWidths], [...s.comments]]
})])
function undoable<T>(wb: Workbook, run: () => T): T {
  const before = state(wb)
  const out = run()
  const after = state(wb)
  expect(after).not.toBe(before)
  wb.undo()
  expect(state(wb)).toBe(before)
  wb.redo()
  expect(state(wb)).toBe(after)
  return out
}

describe('Paste Special', () => {
  const SRC = ['3', '=H1', 'x', '', '=H1', '3', "'t", 'TRUE', '=1/0', '3', '3', '3', '3', '-3', '']
  const DST = ['5', '5', '5', '5', '=H1+1', '=H1+1', '5', '5', '', 'y', 'TRUE', '=1/0', '', '=H1', '=H1']
  const run = (operation: cmd.PasteOperation, what: cmd.PasteWhat) => {
    const { wb, s } = book(SRC.map((v) => [v]))
    put(wb, s.id, 'D1', DST.map((v) => [v]))
    put(wb, s.id, 'H1', [[10]])
    undoable(wb, () => cmd.pasteSpecial(wb, s.id, R('D1'), cmd.copyRanges(wb, s.id, [R('A1:A15')]), { operation, what }))
    return col(wb, s.id, 'D', 1, 15)
  }
  it('composes formulas and numbers with the cells already there', () => {
    expect(run('add', 'all')).toEqual([8, '=5+(K1)', 5, 5, '=(H1+1)+(K1)', '=(H1+1)+3', 5, 5, '=0+(1/0)', 'y', true, '=(1/0)+3', 3, '=(H1)+-3', '=(H1)+0'])
    expect(run('subtract', 'formulas').slice(0, 6)).toEqual([2, '=5-(K1)', 5, 5, '=(H1+1)-(K1)', '=(H1+1)-3'])
    expect(run('multiply', 'values')).toEqual([15, 50, 5, 0, '=(H1+1)*10', '=(H1+1)*3', 5, 5, null, 'y', true, '=(1/0)*3', 0, '=(H1)*-3', '=(H1)*0'])
    expect(run('divide', 'all').slice(0, 5)).toEqual([5 / 3, '=5/(K1)', 5, '#DIV/0!', '=(H1+1)/(K1)'])
  })
  it('links: one cell absolute, more relative, other sheets by name, blanks too', () => {
    const { wb, s } = book([[4], [5]])
    const t = cmd.addSheet(wb, 'My sheet')
    undoable(wb, () => cmd.pasteSpecial(wb, s.id, R('C1'), cmd.copyRanges(wb, s.id, [R('A1')]), { link: true }))
    cmd.pasteSpecial(wb, s.id, R('D1'), cmd.copyRanges(wb, s.id, [R('A1:A3')]), { link: true })
    cmd.pasteSpecial(wb, t.id, R('D1'), cmd.copyRanges(wb, s.id, [R('A1:A2')]), { link: true })
    cmd.pasteSpecial(wb, s.id, R('F1'), cmd.copyRanges(wb, t.id, [R('A1')]), { link: true })
    expect(formulaOrValue(wb, s.id, 'C1')).toBe('=$A$1')
    expect(col(wb, s.id, 'D', 1, 3)).toEqual(['=A1', '=A2', '=A3'])
    expect(col(wb, t.id, 'D', 1, 2)).toEqual(['=Sheet1!A1', '=Sheet1!A2'])
    expect(formulaOrValue(wb, s.id, 'F1')).toBe("='My sheet'!$A$1")
  })
  it('takes only the asked parts', () => {
    const make = () => {
      const { wb, s } = book([['=B1', 2], [7, '']])
      cmd.formatRange(wb, s.id, R('A1:A2'), { numberFormat: '0.00%', font: { bold: true }, border: { top: { style: 'thin', color: '#000000' } } })
      cmd.formatRange(wb, s.id, R('D1:D4'), { fill: { color: '#FFFF00' } })
      cmd.setColWidths(wb, s.id, 0, 0, 200)
      wb.setComment(s.id, 0, 0, { text: 'note' })
      wb.setComment(s.id, 1, 3, { text: 'old' })
      wb.setSheetProp(s.id, 'dataValidations', [{ id: 'v', ranges: [R('A1:A3')], type: 'whole', operator: 'between', formulas: ['B1', 'C1'] }])
      return { wb, s }
    }
    const paste = (what: cmd.PasteWhat, more: cmd.PasteSpecialOptions = {}) => {
      const { wb, s } = make()
      undoable(wb, () => cmd.pasteSpecial(wb, s.id, R('D1'), cmd.copyRanges(wb, s.id, [R('A1:A2')]), { what, ...more }))
      const st = wb.styles.get(s.styleIdAt(0, 3))
      return {
        cells: col(wb, s.id, 'D', 1, 2), bold: !!st.font?.bold, fill: st.fill?.color, nf: st.numberFormat, border: !!st.border?.top, width: s.colWidths.get(3),
        notes: [...s.comments].filter(([k]) => k % 16384 === 3).map(([, c]) => c.text), dv: s.props.dataValidations.map((d) => [d.ranges.map(formatRange).join(), ...d.formulas].join(' '))
      }
    }
    const plain = { cells: [null, null], bold: false, fill: '#FFFF00', nf: undefined, border: false, width: undefined, notes: ['old'], dv: ['A1:A3 B1 C1'] }
    expect(paste('columnWidths')).toEqual({ ...plain, width: 200 })
    expect(paste('comments')).toEqual({ ...plain, notes: ['note'] })
    expect(paste('validation')).toEqual({ ...plain, dv: ['A1:A3 B1 C1', 'D1:D2 E1 F1'] })
    expect(paste('formulasAndNumberFormats')).toEqual({ ...plain, cells: ['=E1', 7], nf: '0.00%' })
    expect(paste('valuesAndNumberFormats')).toEqual({ ...plain, cells: [2, 7], nf: '0.00%' })
    expect(paste('all')).toEqual({ cells: ['=E1', 7], bold: true, fill: undefined, nf: '0.00%', border: true, width: undefined, notes: ['note'], dv: ['A1:A3 B1 C1', 'D1:D2 E1 F1'] })
    expect(paste('allAndColumnWidths').width).toBe(200)
    expect(paste('noBorders')).toMatchObject({ bold: true, border: false, dv: ['A1:A3 B1 C1', 'D1:D2 E1 F1'] })
    expect(paste('formats')).toMatchObject({ cells: [null, null], bold: true, notes: ['old'], dv: ['A1:A3 B1 C1'] })
    expect(paste('values', { transpose: true, operation: 'add' }).cells).toEqual([2, null])
  })
  it('conditional formats: replaced, or merged with the ones there', () => {
    const run = (what: cmd.PasteWhat) => {
      const { wb, s } = book([[5], [5], [5]])
      const style = { fill: { color: '#FF0000' } }
      wb.setSheetProp(s.id, 'conditionalFormats', [
        { id: 'a', priority: 1, ranges: [R('A1:A3')], rules: [{ type: 'cellIs', operator: 'greaterThan', values: ['B1'], style }] },
        { id: 'b', priority: 2, ranges: [R('D1:D3')], rules: [{ type: 'expression', formula: 'D1=9', style }] }
      ])
      undoable(wb, () => cmd.pasteSpecial(wb, s.id, R('D2'), cmd.copyRanges(wb, s.id, [R('A1:A2')]), { what }))
      return [...s.props.conditionalFormats].sort((x, y) => x.priority - y.priority).map((c) => `${c.ranges.map(formatRange).join()} ${JSON.stringify('values' in c.rules[0] ? c.rules[0].values[0] : 'formula' in c.rules[0] ? c.rules[0].formula : '')}`)
    }
    expect(run('all')).toEqual(['D2:D3 "E2"', 'A1:A3 "B1"', 'D1 "D1=9"'])
    expect(run('allMergingConditionalFormats')).toEqual(['D2:D3 "E2"', 'A1:A3 "B1"', 'D1:D3 "D1=9"'])
    expect(run('values')).toEqual(['A1:A3 "B1"', 'D1:D3 "D1=9"'])
  })
  it('a rule keeps its meaning when the first cells of its range are overwritten', () => {
    const { wb, s } = book([[1], [2], [3], [4]])
    wb.setSheetProp(s.id, 'conditionalFormats', [{ id: 'a', priority: 1, ranges: [R('A1:A4')], rules: [{ type: 'expression', formula: 'B1>0', style: {} }] }])
    cmd.pasteSpecial(wb, s.id, R('A1:A2'), cmd.copyRanges(wb, s.id, [R('F9')]))
    expect(s.props.conditionalFormats).toMatchObject([{ ranges: [R('A3:A4')], rules: [{ formula: 'B3>0' }] }])
  })
  it('skip blanks and transpose together', () => {
    const { wb, s } = book([['=C1', '', 3]])
    put(wb, s.id, 'E1', [['a'], ['b'], ['c']])
    undoable(wb, () => cmd.pasteSpecial(wb, s.id, R('E1'), cmd.copyRanges(wb, s.id, [R('A1:C1')]), { skipBlanks: true, transpose: true }))
    expect(col(wb, s.id, 'E', 1, 3)).toEqual(['=G1', 'b', 3])
  })
  it('repeats over a larger target', () => {
    const { wb, s } = book([[1], [2]])
    cmd.pasteSpecial(wb, s.id, R('C1:C4'), cmd.copyRanges(wb, s.id, [R('A1:A2')]), { operation: 'add' })
    expect(col(wb, s.id, 'C', 1, 5)).toEqual([1, 2, 1, 2, null])
  })
})

describe('what a copy takes', () => {
  it('leaves out rows a filter hides, keeps rows hidden by hand', () => {
    const { wb, s } = book([['k', 'f'], ['y', '=A2&ROW(A2)'], ['x', '=A3'], ['y', '=A4&ROW(A4)'], ['x', '=A5'], ['y', '=A6&ROW(A6)']])
    wb.setSheetProp(s.id, 'merges', [R('C5:C6'), R('C1:C2')])
    applyAutoFilter(wb, s.id, { range: R('A1:B6'), columns: { 0: { values: ['y'] } } })
    cmd.pasteSpecial(wb, s.id, R('E10'), cmd.copyRanges(wb, s.id, [R('A1:C6')]))
    expect(col(wb, s.id, 'F', 10, 15)).toEqual(['f', '=E11&ROW(E11)', '=E12&ROW(E12)', '=E13&ROW(E13)', null, null])
    expect(s.props.merges.map(formatRange)).toEqual(['C5:C6', 'C1:C2', 'G10:G11'])
    applyAutoFilter(wb, s.id, undefined)
    cmd.setHidden(wb, s.id, 'row', 2, 2, true)
    cmd.pasteSpecial(wb, s.id, R('E20'), cmd.copyRanges(wb, s.id, [R('A1:B6')]))
    expect(col(wb, s.id, 'E', 20, 25)).toEqual(['k', 'y', 'x', 'y', 'x', 'y'])
  })
  it('a table filter counts too', () => {
    const { wb, s } = book([['k'], ['y'], ['x'], ['y']])
    const id = cmd.createTable(wb, s.id, R('A1:A4'))
    applyAutoFilter(wb, s.id, { range: R('A1:A4'), columns: { 0: { values: ['y'] } } }, 'Filter', id)
    expect(cmd.copyRanges(wb, s.id, [R('A1:A4')]).cells.map((r) => r[0]?.value)).toEqual(['k', 'y', 'y'])
  })
  it('several blocks that line up, and an error when they do not', () => {
    const { wb, s } = book([[1, 2, 3], [4, 5, 6], [7, 8, 9]])
    cmd.pasteSpecial(wb, s.id, R('E1'), cmd.copyRanges(wb, s.id, [R('A3:C3'), R('A1:C1')]))
    expect([col(wb, s.id, 'E', 1, 3), col(wb, s.id, 'G', 1, 3)]).toEqual([[1, 7, null], [3, 9, null]])
    expect(cmd.gridOfRanges([R('A1'), R('C1'), R('A3'), R('C3')])).toMatchObject({ rows: [0, 2], cols: [0, 2] })
    expect(() => cmd.copyRanges(wb, s.id, [R('A1'), R('B2')])).toThrow(cmd.MULTI_COPY_ERROR)
    expect(cmd.gridOfRanges([R('A1:B2'), R('B2:C3')])).toBeNull()
  })
})

describe('Go To Special', () => {
  const at = (rows: (string | number | null)[][], arg: cmd.GoToSpecialArg, sel = 'A1', active = sel.split(':')[0], edit?: (wb: Workbook, id: string) => void) => {
    const { wb, s } = book(rows)
    edit?.(wb, s.id)
    const r = cmd.goToSpecial(wb, s, A(active), sel.split(',').map(R), arg)
    return r.message ?? r.ranges.map(formatRange).join(',')
  }
  const GRID = [[3, '=1+2', 3, 4], ['=A9', '=B9', '=A9', null], ['x', 'X', 'x', 'y'], [null, 0, null, 1], ['TRUE', 1, 'TRUE', null]]
  it('constants and formulas by type, blanks', () => {
    expect(at(GRID, { kind: 'constants', types: { text: false, logicals: false, errors: false } })).toBe('A1,C1:D1,B4:B5,D4')
    expect(at(GRID, { kind: 'constants', types: { numbers: false, logicals: false, errors: false } })).toBe('A3:D3')
    expect(at(GRID, { kind: 'constants', types: { numbers: false, text: false, errors: false } })).toBe('A5,C5')
    expect(at(GRID, { kind: 'formulas' })).toBe('B1:B2,A2,C2')
    expect(at(GRID, { kind: 'formulas', types: { numbers: false } })).toBe('No cells were found.')
    expect(at(GRID, { kind: 'blanks' })).toBe('D2,A4,C4,D5')
    expect(at(GRID, { kind: 'blanks' }, 'A1:C4')).toBe('A4,C4')
  })
  it('blanks leave out cells under a merge', () => {
    expect(at([['m', null, null], [null, null, null], [null, null, 'z']], { kind: 'blanks' }, 'A1', 'A1', (wb, id) => cmd.mergeCells(wb, id, R('A1:B2')))).toBe('C1:C2,A3:B3')
  })
  it('row and column differences', () => {
    expect(at(GRID, { kind: 'rowDifferences' }, 'A1:D5')).toBe('B1,D1:D5,C2,B4:B5')
    expect(at(GRID, { kind: 'rowDifferences' }, 'A1:D5', 'C1')).toBe('B1:B2,D1:D5,A2,B4:B5')
    expect(at(GRID, { kind: 'columnDifferences' }, 'A1:D5')).toBe('A2:D5')
  })
  it('last cell, current region, arrays, notes, objects', () => {
    expect(at(GRID, { kind: 'lastCell' })).toBe('D5')
    expect(at(GRID, { kind: 'currentRegion' }, 'B2')).toBe('A1:D5')
    expect(at([['=SEQUENCE(2,2)']], { kind: 'currentArray' }, 'B2')).toBe('A1:B2')
    expect(at([[1]], { kind: 'currentArray' })).toBe('No cells were found.')
    expect(at(GRID, { kind: 'notes' }, 'A1', 'A1', (wb, id) => { wb.setComment(id, 3, 1, { text: 'n' }); wb.setComment(id, 0, 0, { text: 'n' }) })).toBe('A1,B4')
    expect(at(GRID, { kind: 'objects' })).toBe('No objects were found.')
    const wb = new Workbook(), id = wb.sheets[0].id, shape = (x: number, more = {}) => addShape(wb, id, { kind: 'shape', geom: { preset: 'rect' }, ...more }, { x, y: 10, w: 50, h: 50 }), a = shape(0), b = shape(100), c = shape(200)
    shape(300, { hidden: true })
    const g = groupObjects(wb, id, [a, b])
    expect(cmd.goToSpecial(wb, wb.sheets[0], A('A1'), [], { kind: 'objects' }).objects).toEqual([g, c])
  })
  it('visible cells', () => {
    const hide = (wb: Workbook, id: string) => { cmd.setHidden(wb, id, 'row', 1, 2, true); cmd.setHidden(wb, id, 'col', 1, 1, true) }
    expect(at(GRID, { kind: 'visible' }, 'A1:C5', 'A1', hide)).toBe('A1,C1,A4:A5,C4:C5')
    expect(at(GRID, { kind: 'visible' }, 'A1', 'A1', hide)).toBe('A1,C1:D1,A4:A5,C4:D5')
  })
  it('conditional formats and validation, all or the same', () => {
    const rules = (wb: Workbook, id: string) => {
      wb.setSheetProp(id, 'conditionalFormats', [{ id: 'a', priority: 1, ranges: [R('A1:A2')], rules: [] }, { id: 'b', priority: 2, ranges: [R('A2:B3')], rules: [] }])
      const v = { type: 'whole' as const, operator: 'greaterThan' as const }
      wb.setSheetProp(id, 'dataValidations', [{ id: 'a', ranges: [R('A1')], ...v, formulas: ['1'] }, { id: 'b', ranges: [R('C1:C2')], ...v, formulas: ['1'] }, { id: 'c', ranges: [R('D1')], ...v, formulas: ['2'] }])
    }
    expect(at(GRID, { kind: 'conditionalFormats' }, 'A1', 'A1', rules)).toBe('A1:A3,B2:B3')
    expect(at(GRID, { kind: 'conditionalFormats', same: true }, 'A1', 'A1', rules)).toBe('A1:A2')
    expect(at(GRID, { kind: 'validation' }, 'A1', 'A1', rules)).toBe('A1,C1:C2,D1')
    expect(at(GRID, { kind: 'validation', same: true }, 'A1', 'A1', rules)).toBe('A1,C1:C2')
    expect(at(GRID, { kind: 'validation', same: true }, 'B4', 'B4', rules)).toBe('No cells were found.')
  })
  it('precedents and dependents, direct and all', () => {
    const chain = [[1, '=A1', '=B1'], [2, '=SUM(A1:A3)', '=B2*2'], [3, null, '=SUM(B:B)']]
    expect(at(chain, { kind: 'precedents' }, 'C2')).toBe('B2')
    expect(at(chain, { kind: 'precedents', allLevels: true }, 'C2')).toBe('A1:A3,B2')
    expect(at(chain, { kind: 'dependents' }, 'A1')).toBe('B1:B2')
    expect(at(chain, { kind: 'dependents', allLevels: true }, 'A1')).toBe('B1:B2,C1:C3')
    expect(at(chain, { kind: 'precedents' }, 'C3')).toBe('B1:B3')
  })
  it('stays fast on a large sheet', () => {
    const { wb, s } = book()
    const n = 60_000
    cmd.setRangeInputs(wb, s.id, { row: 0, col: 0 }, Array.from({ length: n }, (_, i) => [i + 1, i ? `=B${i}+A${i + 1}` : '=A1', i % 100 ? 'x' : null]))
    const t0 = performance.now()
    const go = (arg: cmd.GoToSpecialArg, sel = 'A1') => cmd.goToSpecial(wb, s, A(sel.split(':')[0]), [R(sel)], arg).ranges.map(formatRange)
    expect(go({ kind: 'constants', types: { text: false } })).toEqual([`A1:A${n}`])
    expect(go({ kind: 'formulas' })).toEqual([`B1:B${n}`])
    expect(go({ kind: 'blanks' })).toHaveLength(n / 100)
    expect(go({ kind: 'dependents', allLevels: true }, 'A5')).toEqual([`B5:B${n}`])
    expect(go({ kind: 'precedents', allLevels: true }, `B${n}`)).toEqual([`A1:A${n}`, `B1:B${n - 1}`])
    // Generous: a busy PC must not fail this, but a per-cell or quadratic search would.
    expect(performance.now() - t0).toBeLessThan(8000)
  })
})

describe('Advanced Filter', () => {
  const LIST = [['Name', 'Dept', 'Pay', 'Joined'], ['ann', 'Ops', 10, '1/5/2024'], ['Anna', 'Sales', 20, '2/6/2024'], ['bob', 'Ops', 30, '3/7/2024'], ['Bobby', 'ops', 30, '3/7/2024'], [null, 'Sales', 5, null], ['cy*d', 'X', '=1/0', '1/1/2020'], ['ann', 'Ops', 10, '1/5/2024'], ['ANN', 'Ops', 10, '1/5/2024']]
  const rows = (crit: (string | number | null)[][], unique = false) => {
    const { wb, s } = book(LIST)
    put(wb, s.id, 'F1', crit)
    return cmd.advancedMatches(wb, s, { range: R('A1:D9'), criteria: { range: { start: A('F1'), end: { row: crit.length - 1, col: 4 + Math.max(...crit.map((r) => r.length)) } } }, unique }).map((r) => r + 1).join()
  }
  it.each<[string, (string | number | null)[][], string]>([
    ['text begins with', [['Name'], ['ann']], '2,3,8,9'],
    ['exact text', [['Name'], ['="=ann"']], '2,8,9'],
    ['greater than', [['Pay'], ['>10']], '3,4,5'],
    ['AND in a row', [['Dept', 'Pay'], ['ops', '>=30']], '4,5'],
    ['OR over rows', [['Dept', 'Pay'], ['sales', null], [null, 30]], '3,4,5,6'],
    ['a column twice', [['Pay', 'Pay'], ['>5', '<30']], '2,3,8,9'],
    ['not equal', [['Name'], ['<>ann']], '3,4,5,6,7'],
    ['blank', [['Name'], ['="="']], '6'],
    ['not blank', [['Name'], ['<>']], '2,3,4,5,7,8,9'],
    ['wildcards', [['Name'], ['*b?']], '4,5'],
    ['escaped wildcard', [['Name'], ['cy~*d']], '7'],
    ['computed', [['calc'], ['=C2>AVERAGE($C$2:$C$5)']], '4,5'],
    ['computed without a heading', [[null], ['=B2="Ops"']], '2,4,5,8,9'],
    ['dates', [['Joined'], ['>1/31/2024']], '3,4,5'],
    ['number', [['Pay'], [10]], '2,8,9'],
    ['text after', [['Name'], ['>b']], '4,5,7'],
    ['an unknown heading', [['Nope'], ['x']], ''],
    ['an empty row matches all', [['Name'], ['ann'], [null]], '2,3,4,5,6,7,8,9'],
    ['computed and plain', [['Name', 'c'], ['ann', '=C2=10']], '2,8,9'],
    ['not like', [['Name'], ['<>ann*']], '4,5,6,7'],
    ['error value', [['Pay'], ['#DIV/0!']], '7'],
    ['a truth value', [['Dept'], ['=TRUE']], '']
  ])('%s', (_name, crit, want) => expect(rows(crit)).toBe(want))
  it('in place: hides rows, replaces the AutoFilter, clears, follows edits', () => {
    const { wb, s } = book(LIST)
    put(wb, s.id, 'F1', [['Name'], ['ann']])
    applyAutoFilter(wb, s.id, { range: R('A1:D9'), columns: { 1: { values: ['X'] } } })
    const res = undoable(wb, () => cmd.advancedFilter(wb, s.id, { range: R('A1:D9'), criteria: { range: R('F1:F2') }, unique: true }))
    expect(res).toEqual({ found: 2, total: 8 })
    expect([...s.hiddenRows].sort()).toEqual([3, 4, 5, 6, 7, 8])
    expect(s.props.autoFilter).toBeUndefined()
    expect(rowIsFiltered(s.props, 4)).toBe(true)
    put(wb, s.id, 'H1', [['=SUBTOTAL(9,C2:C9)']])
    expect(s.getValue(0, 7)).toBe(30)
    cmd.insertRows(wb, s.id, 0, 1)
    expect(s.props.advancedFilter).toEqual({ range: R('A2:D10'), criteria: R('F2:F3'), unique: true })
    undoable(wb, () => cmd.clearAdvancedFilter(wb, s.id))
    expect(s.hiddenRows.size).toBe(0)
    cmd.advancedFilter(wb, s.id, { range: R('A2:D10'), criteria: { range: R('F2:F3') } })
    applyAutoFilter(wb, s.id, { range: R('A2:D10'), columns: {} })
    expect([s.hiddenRows.size, s.props.advancedFilter]).toEqual([0, undefined])
  })
  it('copies to another place: all or chosen columns, unique rows, clearing what stood below', () => {
    const { wb, s } = book(LIST)
    const t = cmd.addSheet(wb, 'Out')
    put(wb, t.id, 'A1', [['Pay', 'Name'], ['old', 'old'], ...Array.from({ length: 9 }, () => ['old', 'old', 'kept'])])
    undoable(wb, () => cmd.advancedFilter(wb, s.id, { range: R('A1:D9'), copyTo: { sheetId: t.id, range: R('A1:B1') }, unique: true }))
    expect(col(wb, t.id, 'A', 1, 8)).toEqual(['Pay', 10, 20, 30, 30, 5, '#DIV/0!', null])
    expect(col(wb, t.id, 'B', 1, 8)).toEqual(['Name', 'ann', 'Anna', 'bob', 'Bobby', null, 'cy*d', null])
    expect(formulaOrValue(wb, t.id, 'C11')).toBe('kept')
    const all = cmd.advancedFilter(wb, s.id, { range: R('A1:D9'), copyTo: { range: R('J1') } })
    expect(formatRange(all.output!.range)).toBe('J1:M9')
    expect(wb.styles.get(s.styleIdAt(1, 12)).numberFormat).toBe(wb.styles.get(s.styleIdAt(1, 3)).numberFormat)
    put(wb, t.id, 'E1', [['Zip']])
    expect(() => cmd.advancedFilter(wb, s.id, { range: R('A1:D9'), copyTo: { sheetId: t.id, range: R('E1') } })).toThrow('invalid field name')
    expect(() => cmd.advancedFilter(wb, s.id, { range: R('A1:D9'), copyTo: { range: R('A6') } })).toThrow('overlaps')
  })
})

describe('names', () => {
  it('knows which names Excel takes', () => {
    const { wb } = book()
    const ok = (n: string) => cmd.nameProblem(wb, n) === null
    expect(['a', 'XFE1', '_x', 'a?', 'a.b', 'a\\b', 'AAA1048577', 'é', 'Übersicht'].filter((n) => !ok(n))).toEqual([])
    expect(['c', 'R', 'r1c1', 'R1', 'A1', 'XFD1', '1a', 'a b', '.a', 'TRUE', 'RC', 'r2', 'c5', 'R1C', '', 'a-b'].filter(ok)).toEqual([])
  })
  it('defines, edits and deletes', () => {
    const { wb, s } = book([[5]])
    undoable(wb, () => cmd.defineName(wb, { name: 'Rate', formula: '=Sheet1!$A$1', comment: 'c' }))
    expect(() => cmd.defineName(wb, { name: 'rate', formula: '1' })).toThrow('already exists')
    cmd.defineName(wb, { name: 'rate', formula: '7', scopeSheetId: s.id })
    expect(cmd.findName(wb, 'RATE', s.id)?.formula).toBe('7')
    undoable(wb, () => cmd.defineName(wb, { name: 'Speed', formula: 'Sheet1!$A$1*2' }, { name: 'RATE' }))
    expect(wb.names.map((n) => n.name)).toEqual(['Speed', 'rate'])
    undoable(wb, () => cmd.deleteNames(wb, [{ name: 'speed' }]))
    expect(wb.names).toHaveLength(1)
    expect(() => cmd.defineName(wb, { name: 'x', formula: 'SUM(' })).toThrow()
  })
  it('creates names from labels as Excel does', () => {
    const { wb, s } = book([[null, 'My Col', 2024, "'A1", 'x/y', 'Net  Pay', 'R', 'TRUE', 'a.b-c'], ['row 1', 1, 2, 3, 4, 5, 6, 7, 8], ['_z', 1, 2, 3, 4, 5, 6, 7, 8], [null, 1, 2]])
    expect(cmd.guessNameEdges(wb, s.id, R('A1:B3'))).toEqual({ top: true, left: true })
    undoable(wb, () => cmd.createNamesFromSelection(wb, s.id, R('A1:I4'), { top: true, left: true }))
    expect(Object.fromEntries(wb.names.map((n) => [n.name, n.formula]))).toEqual({
      My_Col: 'Sheet1!$B$2:$B$4', A1_: 'Sheet1!$D$2:$D$4', x_y: 'Sheet1!$E$2:$E$4', Net__Pay: 'Sheet1!$F$2:$F$4', R_: 'Sheet1!$G$2:$G$4', 'a.b_c': 'Sheet1!$I$2:$I$4', row_1: 'Sheet1!$B$2:$I$2', _z: 'Sheet1!$B$3:$I$3'
    })
    expect(cmd.namesFromSelection(wb, s.id, R('A1:B3'), { top: true }).existing).toEqual(['My_Col'])
    const b = book([['h', 'i'], [1, 2], [3, 4], ['bot', 'bot2']])
    cmd.createNamesFromSelection(b.wb, b.s.id, R('A1:B4'), { top: true, bottom: true })
    expect(b.wb.names.map((n) => n.name + n.formula.slice(6))).toEqual(['h!$A$2:$A$3', 'i!$B$2:$B$3', 'bot!$A$2:$A$3', 'bot2_!$B$2:$B$3'])
  })
})

describe('watches', () => {
  it('follow their cells through edits, and the list shows names, values and formulas', () => {
    const { wb, s } = book([[5], ['=A1*2']])
    cmd.formatRange(wb, s.id, R('A2'), { numberFormat: '0.00' })
    cmd.defineName(wb, { name: 'Twice', formula: '=Sheet1!$A$2' })
    undoable(wb, () => cmd.addWatches(wb, s.id, [R('A1:A2'), R('A2'), R('C5')]))
    expect(cmd.watchRows(wb).map((w) => [w.sheet, w.row, w.col, w.name, w.value, w.formula])).toEqual([
      ['Sheet1', 0, 0, '', '5', ''], ['Sheet1', 1, 0, 'Twice', '10.00', '=A1*2'], ['Sheet1', 4, 2, '', '', '']])
    undoable(wb, () => cmd.insertRows(wb, s.id, 1, 2))
    expect(s.props.watches).toEqual([A('A1'), A('A4'), A('C7')])
    undoable(wb, () => cmd.deleteCols(wb, s.id, 2, 1))
    expect(s.props.watches).toEqual([A('A1'), A('A4')])
    const t = cmd.addSheet(wb, 'Other')
    undoable(wb, () => cmd.moveRange(wb, s.id, R('A4'), t.id, A('B2')))
    expect([s.props.watches, t.props.watches]).toEqual([[A('A1')], [A('B2')]])
    undoable(wb, () => cmd.deleteWatches(wb, [{ sheetId: t.id, row: 1, col: 1 }, { sheetId: s.id, row: 0, col: 0 }]))
    expect(cmd.watchRows(wb)).toEqual([])
    expect(() => cmd.addWatches(wb, s.id, [R('A1:Z100')])).toThrow('at most 1000')
  })
})
