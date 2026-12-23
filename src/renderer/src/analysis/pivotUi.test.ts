// PivotTable commands as the ribbon, the menus and the Fields pane run them, with the document
// here or on the (in-process) DocumentHost (vitest.dochost.config.ts).
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import * as cmd from '@core/commands'
import { createEngine } from '@core/engine'
import { parseRange } from '@core/model/address'
import { Workbook } from '@core/model/workbook'
import type { PivotDef } from '@core/pivot/types'
import { run } from '../commands/registry'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { registerAnalysisActions } from './analysisActions'
import { inTurn, usePivotMenu } from './pivotCalls'
import { dropPivotItem, pivotCellMenu, pivotDoubleClick, pivotPart } from './pivotGrid'

registerAnalysisActions()
const doc = () => useDoc.getState()
const sheet = () => doc().workbook.getSheet(doc().activeSheetId)!
const pivot = (): PivotDef => sheet().props.pivots![0]
const select = (a1: string) => {
  const r = parseRange(a1)!
  doc().setSelection({ active: r.start, ranges: [r] })
}
/** Run a command and wait until it is through. */
const go = async (id: string, arg?: unknown) => {
  run(id, arg)
  await inTurn(() => {})
}
const labels = () => {
  const o = pivot().output!
  return Array.from({ length: o.end.row - o.start.row + 1 }, (_, i) => sheet().getValue(o.start.row + i, o.start.col))
}

beforeEach(() => {
  const wb = new Workbook()
  createEngine(wb)
  const src = wb.sheets[0].id
  cmd.setRangeInputs(wb, src, { row: 0, col: 0 }, [
    ['Region', 'Product', 'Sales'], ['East', 'Apple', 10], ['West', 'Apple', 20], ['East', 'Pear', 5], ['West', 'Pear', 15], ['East', 'Fig', 7]
  ])
  const p = cmd.createPivot(wb, { source: { sheetId: src, range: parseRange('A1:C6')! }, newSheet: true, style: 'PivotStyleLight16', rows: [{ field: 'Region' }, { field: 'Product' }], values: [{ field: 'Sales', agg: 'sum' }] })
  doc().setWorkbook(wb)
  doc().setActiveSheet(p.sheetId)
  select('A3')
})
afterEach(() => {
  useUi.getState().set({ dialog: null })
  doc().setWorkbook(new Workbook())
})

describe('PivotTable commands', () => {
  it('changes layout, style and totals of the report under the cursor, one undo step each', async () => {
    await go('pivot.layout', 'tabular')
    expect(sheet().getValue(2, 1)).toBe('Product')
    await go('pivot.style', 'PivotStyleMedium9')
    await go('pivot.styleOption', 'rowStripes')
    expect(pivot()).toMatchObject({ layout: 'tabular', style: 'PivotStyleMedium9', styleOptions: { rowStripes: true } })
    await go('pivot.grandTotals', 'off')
    expect(labels().at(-1)).toBe('West Total')
    for (let i = 0; i < 4; i++) doc().workbook.undo()
    expect(pivot()).toMatchObject({ style: 'PivotStyleLight16' })
    expect(sheet().getValue(2, 1)).toBe('Sum of Sales')
  })

  it('starts each change from the result of the one before, also when they are asked for at once', async () => {
    run('pivot.blankRows', true)
    run('pivot.layout', 'outline')
    run('pivot.blankRows', false)
    run('pivot.repeatLabels', true)
    await inTurn(() => {})
    expect(pivot().layout).toBe('outline')
    expect(pivot().rows.map((f) => [f.blankRow, f.repeatLabels])).toEqual([[undefined, true], [undefined, true]])
  })

  it('collapses with a double-click, shows the rows behind a value with another', async () => {
    select('A4')
    expect(pivotDoubleClick(sheet(), 3, 0)).toBe(true)
    await inTurn(() => {})
    await Promise.resolve()
    expect(pivot().rows[0].collapsed).toEqual(['East'])
    expect(labels()).toEqual(['Row Labels', 'East', 'West', 'Apple', 'Pear', 'Grand Total'])
    select('B5')
    expect(pivotDoubleClick(sheet(), 4, 1)).toBe(true)
    await inTurn(() => {})
    expect(sheet().props.pivots ?? []).toHaveLength(0)
    expect([1, 2].map((r) => sheet().getValue(r, 0))).toEqual(['West', 'West'])
  })

  it('groups selected items, renames by menu, sorts, filters and ungroups', async () => {
    select('A5:A6')
    await go('pivot.group')
    expect(pivot().groups).toEqual([{ name: 'Product2', base: 'Product', by: 'items', groups: [{ name: 'Group1', items: ['Apple', 'Fig'] }] }])
    await go('pivot.ungroup')
    select('A4')
    await go('pivot.sort', 'desc')
    expect(labels()[1]).toBe('West')
    await go('pivot.keepOnly')
    expect(labels()).toEqual(['Row Labels', 'West', 'Apple', 'Pear', 'Grand Total'])
    await go('pivot.clearFilters')
    expect(labels()).toContain('East')
  })

  it('reorders items when a label is dropped on another one', async () => {
    const at = (a1: string) => parseRange(a1)!
    expect(dropPivotItem(sheet(), at('A8'), at('A4'))).toBe(true)
    await new Promise((ok) => setTimeout(ok, 5))
    expect(labels()[1]).toBe('West')
    // Values are not labels: that is an ordinary move, which the report refuses.
    expect(dropPivotItem(sheet(), at('B4'), at('B5'))).toBe(false)
  })

  it('summarizes and shows the value field of the cell, and asks when a base is needed', async () => {
    select('B4')
    await go('pivot.summarizeBy', 'count')
    expect(pivot().values).toEqual([{ field: 'Sales', agg: 'count' }])
    await go('pivot.showAs', 'percentOfGrandTotal')
    expect(pivot().values[0].showAs).toBe('percentOfGrandTotal')
    await go('pivot.showAs', 'difference')
    expect(useUi.getState().dialog).toMatchObject({ type: 'pivotValueField', index: 0, showAs: 'difference' })
  })

  it('offers the menu that fits the cell', () => {
    const names = () => pivotCellMenu()!.map((i) => ('label' in i ? i.label : '-'))
    select('B4')
    expect(pivotPart(pivot(), 3, 1)).toBe('value')
    expect(names()).toContain('Summarize Values By')
    select('A4')
    expect(names()).toContain('Expand/Collapse')
    select('H20')
    expect(pivotCellMenu()).toBeNull()
  })

  it('only explains a report it cannot change', () => {
    const s = sheet()
    s.props.pivots = [{ ...pivot(), readOnly: 'It uses the Data Model.' }]
    run('pivot.layout', 'tabular')
    expect(pivot().layout).toBeUndefined()
    expect(pivotCellMenu()!.some((i) => 'label' in i && i.label === 'About This PivotTable…')).toBe(true)
    expect(usePivotMenu.getState().open).toBeNull()
  })
})
