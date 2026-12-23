import { describe, expect, it } from 'vitest'
import { computePivot, type PivotSource } from './compute'
import { pivotButton, pivotCellStyle, pivotFold, pivotStyle, PIVOT_STYLE_GROUPS } from './styles'
import type { PivotDef } from './types'

const src: PivotSource = { headers: ['Region', 'Product', 'Sales'], rows: [['East', 'Apple', 1], ['East', 'Pear', 2], ['West', 'Apple', 3]] }
const report = (p: Partial<PivotDef>): PivotDef => {
  const def: PivotDef = { id: 'p', name: 'P', source: { sheetId: 's', range: { start: { row: 0, col: 0 }, end: { row: 3, col: 2 } } }, location: { row: 10, col: 2 }, rows: [{ field: 'Region' }, { field: 'Product' }], cols: [], values: [{ field: 'Sales', agg: 'sum' }], filters: [], style: 'PivotStyleLight16', ...p }
  def.report = computePivot(def, src).report
  return def
}
const light16 = pivotStyle('PivotStyleLight16')!

describe('PivotTable styles', () => {
  it('knows every built-in style', () => {
    for (const g of PIVOT_STYLE_GROUPS) for (const n of g.names) expect(pivotStyle(n), n).toBeTruthy()
    expect(pivotStyle('Mine')).toBeUndefined()
    expect(pivotStyle('')).toBeUndefined()
  })
  it('paints the default style as Excel does', () => {
    const d = report({})
    const at = (r: number, c: number) => pivotCellStyle(light16, d, 10 + r, 2 + c)
    expect(at(0, 0)).toMatchObject({ fill: '#D9E1F2', bold: true, bottom: { style: 'thin', color: '#8EA9DB' } })
    expect(at(1, 1)).toMatchObject({ bold: true })
    expect(at(1, 0)?.fill).toBeUndefined()
    expect(at(2, 0)).toEqual({})
    expect(at(6, 1)).toMatchObject({ fill: '#D9E1F2', bold: true, top: { style: 'thin' } })
    expect(at(7, 0)).toBeNull()
    expect(at(0, 2)).toBeNull()
  })
  it('bands rows and leaves out header looks when switched off', () => {
    const d = report({ styleOptions: { rowStripes: true, rowHeaders: false, colHeaders: false } })
    expect(pivotCellStyle(light16, d, 11, 2)).toEqual({ fill: '#D9D9D9' })
    expect(pivotCellStyle(light16, d, 12, 2)).toEqual({})
    expect(pivotCellStyle(light16, d, 10, 2)).toEqual({})
  })
})

describe('buttons of a report', () => {
  const none = () => false
  it('puts expand and collapse marks on groups', () => {
    const d = report({ rows: [{ field: 'Region', collapsed: ['West'] }, { field: 'Product' }] })
    expect([1, 2, 4, 5].map((r) => pivotFold(d, 10 + r, 2, none))).toEqual(['open', null, 'closed', null])
    expect(pivotFold({ ...d, options: { showButtons: false } }, 11, 2, none)).toBeNull()
    const t = report({ layout: 'tabular', rows: [{ field: 'Region', collapsed: ['West'] }, { field: 'Product' }] })
    expect([1, 2, 3, 4].map((r) => pivotFold(t, 10 + r, 2, none))).toEqual(['open', null, null, 'closed'])
    const c = report({ rows: [], cols: [{ field: 'Region' }, { field: 'Product' }] })
    expect(pivotFold(c, 11, 3, none)).toBe('open')
    expect(pivotFold(c, 12, 3, none)).toBeNull()
  })
  it('puts drop-down buttons on captions and report filters', () => {
    const d = report({ filters: [{ field: 'Product' }], rows: [{ field: 'Region' }], cols: [] })
    expect(pivotButton(d, 10, 3)).toEqual({ area: 'filters', fields: [0] })
    expect(pivotButton(d, 12, 2)).toEqual({ area: 'rows', fields: [0] })
    expect(pivotButton(d, 12, 3)).toBeNull()
    const t = report({ layout: 'outline' })
    expect(pivotButton(t, 10, 3)).toEqual({ area: 'rows', fields: [1] })
    const m = report({ rows: [{ field: 'Region' }], cols: [{ field: 'Product' }] })
    expect(pivotButton(m, 10, 3)).toEqual({ area: 'cols', fields: [0] })
    expect(pivotButton(m, 11, 2)).toEqual({ area: 'rows', fields: [0] })
  })
})
