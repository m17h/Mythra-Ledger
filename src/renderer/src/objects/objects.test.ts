import { beforeEach, describe, expect, it } from 'vitest'
import { Workbook } from '@core/model/workbook'
import * as cmd from '@core/commands'
import { addChart } from '@core/commands/objects'
import { chartFromRange } from '@core/charts/fromRange'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { registerActions } from '../commands/actions'
import { isEnabled, run } from '../commands/registry'
import { registerObjectActions, chartWithRange } from './objectActions'
import { installObjectSelectionTracking, useObjects } from './state'
import { placeInPanes } from './placement'
import { buildAxes } from '../grid/layout'
import { selectCell } from '../commands/nav'

registerActions()
registerObjectActions()
installObjectSelectionTracking()
const tick = () => new Promise((r) => setTimeout(r, 0))

function fresh(): Workbook {
  const wb = new Workbook()
  useDoc.getState().setWorkbook(wb)
  useUi.setState({ editing: null, dialog: null, clip: null })
  useObjects.setState({ selected: null, clipboard: null })
  const s = wb.sheets[0]
  const rows = [['', 'A', 'B'], ['x', '1', '2'], ['y', '3', '4']]
  wb.transact('seed', () => rows.forEach((r, i) => r.forEach((v, j) => cmd.setCellInput(wb, s.id, i, j, v))))
  return wb
}
const anchor = { from: { row: 5, col: 5 }, to: { row: 15, col: 10 } }

describe('objects and the shared edit commands', () => {
  let wb: Workbook
  beforeEach(() => {
    wb = fresh()
  })
  const chart = () => {
    const s = wb.sheets[0]
    const id = addChart(wb, s.id, { ...chartFromRange(wb, s, { start: { row: 0, col: 0 }, end: { row: 2, col: 2 } }, 'column'), anchor })
    useObjects.getState().select({ sheetId: s.id, id, kind: 'chart' })
    return id
  }

  it('edit.cut then edit.paste restores the chart with nothing selected', async () => {
    chart()
    const s = wb.sheets[0]
    run('edit.cut')
    await tick()
    expect(s.props.charts).toHaveLength(0)
    expect(useObjects.getState().selected).toBeNull()
    expect(isEnabled('edit.paste')).toBe(true)
    selectCell({ row: 20, col: 2 }, false)
    run('edit.paste')
    await tick()
    expect(s.props.charts).toHaveLength(1)
    expect(s.props.charts[0].anchor.from).toMatchObject({ row: 20, col: 2 })
    expect(s.props.charts[0].anchor.to.row - s.props.charts[0].anchor.from.row).toBe(10)
    expect(useObjects.getState().selected?.id).toBe(s.props.charts[0].id)
    // cells untouched
    expect(s.getValue(20, 2)).toBeNull()
  })

  it('edit.copy + edit.paste duplicates with an offset; copying cells supersedes it', async () => {
    chart()
    const s = wb.sheets[0]
    run('edit.copy')
    await tick()
    run('edit.paste')
    await tick()
    expect(s.props.charts).toHaveLength(2)
    expect(s.props.charts[1].anchor.from.row).toBe(6)
    // now copy cells: paste must paste cells, not another chart
    selectCell({ row: 1, col: 1 }, false)
    run('edit.copy')
    await tick()
    expect(useObjects.getState().clipboard).toBeNull()
  })

  it('edit.delete (native menu / Delete key) removes the chart, not A1', async () => {
    chart()
    const s = wb.sheets[0]
    run('edit.delete')
    await tick()
    expect(s.props.charts).toHaveLength(0)
    expect(s.getValue(1, 1)).toBe(1)
    expect(s.getValue(0, 1)).toBe('A')
  })

  it('edit.fillDown with a chart selected duplicates it instead of filling cells', async () => {
    chart()
    run('edit.fillDown')
    await tick()
    expect(wb.sheets[0].props.charts).toHaveLength(2)
  })

  it('Select Data rebuilds series from the range given now (dialog Enter commits it)', () => {
    const s = wb.sheets[0]
    const id = chart()
    const c = s.props.charts.find((x) => x.id === id)!
    const next = chartWithRange(wb, s.id, c, '=Sheet1!$A$1:$B$3')
    expect(typeof next).not.toBe('string')
    expect((next as typeof c).series).toHaveLength(1)
    expect(chartWithRange(wb, s.id, c, 'nonsense!!')).toMatch(/not valid/)
  })
})

describe('object placement across frozen panes', () => {
  it('an object straddling the frozen split is placed (content and frame) in both panes consistently', () => {
    const wb = new Workbook()
    const s = wb.sheets[0]
    const { rows, cols } = buildAxes(s, 1, 99)
    const vp = { geom: { rows, cols, zoom: 1, headerW: 40, headerH: 20, frozenRows: 4, frozenCols: 0 }, width: 900, height: 600, scrollX: 0, scrollY: 0 }
    // rows 2..8 at 20px: spans the frozen split at row 4
    const rect = { x: 64, y: 40, w: 200, h: 140 }
    const at = placeInPanes(vp, rect)
    expect(at.map((p) => [p.pane.frozenRows, p.pane.frozenCols])).toEqual([
      [true, false],
      [false, false]
    ])
    const [top, bottom] = at
    // Frozen pane (rows 1-4) shows the top; the main pane starts at sheet y 80, so the same object
    // sits 40px above its clip top there.
    expect(top.y).toBe(40)
    expect(bottom.y).toBe(-40)
    expect(top.x).toBe(bottom.x)
    // Scrolling moves only the main-pane part.
    const scrolled = placeInPanes({ ...vp, scrollY: 60 }, rect)
    expect(scrolled.map((p) => p.y)).toEqual([40, -100])
  })
})
