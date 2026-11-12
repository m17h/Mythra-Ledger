import { describe, expect, it, vi } from 'vitest'
import { Workbook } from '@core/model/workbook'
import { parseRange } from '@core/model/address'
import * as cmd from '@core/commands'
import { drawGrid, LIGHT_THEME, viewportFormatted, VIEWPORT_FORMAT_LIMIT } from './render'
import { drawOverlay } from './overlay'
import { buildAxes, type Viewport } from './layout'
import { CfEvaluator } from './cf'

/** A permissive CanvasRenderingContext2D stand-in that records call counts. */
function mockCtx(): { ctx: CanvasRenderingContext2D; calls: Map<string, number> } {
  const calls = new Map<string, number>()
  const state: Record<string, unknown> = {}
  const gradient = { addColorStop() {} }
  const ctx = new Proxy(state, {
    get(target, prop: string) {
      if (prop in target) return target[prop]
      return (...args: unknown[]) => {
        calls.set(prop, (calls.get(prop) ?? 0) + 1)
        if (prop === 'measureText') return { width: String(args[0]).length * 7 }
        if (prop === 'createLinearGradient') return gradient
        return undefined
      }
    },
    set(target, prop: string, value) {
      target[prop] = value
      return true
    }
  }) as unknown as CanvasRenderingContext2D
  return { ctx, calls }
}

function viewport(wb: Workbook, frozen = { rows: 0, cols: 0 }, scroll = { x: 0, y: 0 }): Viewport {
  const sheet = wb.sheets[0]
  const { rows, cols } = buildAxes(sheet, sheet.props.zoom, 1)
  return { geom: { rows, cols, zoom: 1, headerW: 40, headerH: 20, frozenRows: frozen.rows, frozenCols: frozen.cols }, width: 1200, height: 700, scrollX: scroll.x, scrollY: scroll.y }
}

describe('grid renderer (smoke)', () => {
  it('renders typed values without promoting and bounds format entries by viewport', () => {
    const w = new Workbook(), sheet = w.sheets[0]
    sheet.loadColumns(0, [{ col: 0, tags: new Uint8Array(5000).fill(2), nums: new Float64Array(5000).fill(3) }])
    const get = vi.spyOn(sheet.cells, 'get').mockImplementation(() => { throw new Error('promoted') })
    const first = viewportFormatted(sheet, 0, 0, sheet.cells.peek(0)!, '0.00')
    expect(viewportFormatted(sheet, 0, 0, sheet.cells.peek(0)!, '0.00')).toBe(first)
    for (let r = 1; r <= VIEWPORT_FORMAT_LIMIT; r++) viewportFormatted(sheet, r, 0, { value: 3 }, '0.00')
    expect(viewportFormatted(sheet, 0, 0, sheet.cells.peek(0)!, '0.00')).not.toBe(first)
    sheet.cells.writeValue(0, 7)
    expect(viewportFormatted(sheet, 0, 0, sheet.cells.peek(0)!, '0.00').text).toBe('7.00')
    drawGrid(mockCtx().ctx, { wb: w, sheet, vp: viewport(w), theme: LIGHT_THEME, selection: { active: { row: 0, col: 0 }, ranges: [parseRange('A1')!] }, showFormulas: false, editingCell: null, cf: new CfEvaluator(w, sheet), now: 0, filterButtons: null })
    expect(get).not.toHaveBeenCalled()
  })
  const wb = new Workbook()
  const s = wb.sheets[0]
  cmd.setRangeInputs(wb, s.id, { row: 0, col: 0 }, [
    ['Header that overflows into neighbours', null, 'x'],
    [1, 2.5, '=A2+B2'],
    [3.14159265358979, 'wrap me please across lines', true],
    ['right', 12345678901234, '#N/A']
  ])
  cmd.formatRange(wb, s.id, parseRange('A1:C1')!, { font: { bold: true, color: '#FF0000' }, fill: { color: '#FFFF00' } })
  cmd.formatRange(wb, s.id, parseRange('B3')!, { alignment: { wrapText: true, vertical: 'top' } })
  cmd.formatRange(wb, s.id, parseRange('A4')!, { alignment: { horizontal: 'right', textRotation: 45 } })
  cmd.formatRange(wb, s.id, parseRange('C4')!, { alignment: { textRotation: 255 } })
  cmd.setBorders(wb, s.id, parseRange('A1:C4')!, 'all', { style: 'dashed', color: '#0000FF' })
  cmd.setBorders(wb, s.id, parseRange('A1:C4')!, 'outside', { style: 'double' })
  cmd.mergeCells(wb, s.id, parseRange('E2:F4')!, 'center')
  cmd.setCellInput(wb, s.id, 1, 4, 'merged')
  wb.setComment(s.id, 1, 0, { text: 'hi' })
  wb.setHyperlink(s.id, 2, 0, { target: 'https://example.com' })
  cmd.setHidden(wb, s.id, 'row', 6, 8, true)
  cmd.setColWidths(wb, s.id, 3, 3, 120)
  s.props = {
    ...s.props,
    conditionalFormats: [
      { id: 'a', priority: 1, ranges: [parseRange('A2:B4')!], rules: [{ type: 'cellIs', operator: 'greaterThan', values: ['2'], style: { fill: { color: '#FFC7CE' } } }] },
      { id: 'b', priority: 2, ranges: [parseRange('A2:A4')!], rules: [{ type: 'dataBar', color: '#638EC6' }] },
      { id: 'c', priority: 3, ranges: [parseRange('B2:B4')!], rules: [{ type: 'iconSet', iconSet: '3Arrows' }] },
      { id: 'd', priority: 4, ranges: [parseRange('A2:B4')!], rules: [{ type: 'colorScale', colors: ['#F8696B', '#63BE7B'], stops: ['min', 'max'] }] }
    ],
    autoFilter: { range: parseRange('A1:C4')!, columns: {} }
  }
  const params = (vp: Viewport) => ({
    wb,
    sheet: s,
    vp,
    theme: LIGHT_THEME,
    selection: { active: { row: 1, col: 1 }, ranges: [parseRange('B2:C3')!] },
    showFormulas: false,
    editingCell: null,
    cf: new CfEvaluator(wb, s),
    now: 100,
    filterButtons: { row: 0, first: 0, last: 2, filtered: new Set([1]) }
  })

  it('draws a populated sheet without throwing', () => {
    const { ctx, calls } = mockCtx()
    const res = drawGrid(ctx, params(viewport(wb)))
    expect(calls.get('fillText')).toBeGreaterThan(20)
    expect(calls.get('stroke')).toBeGreaterThan(5)
    expect(res.animating).toBe(false)
  })

  it('draws with frozen panes, scrolling and formulas shown', () => {
    const { ctx } = mockCtx()
    drawGrid(ctx, { ...params(viewport(wb, { rows: 1, cols: 1 }, { x: 30, y: 15 })), showFormulas: true })
  })

  it('draws far into the sheet quickly', () => {
    const { ctx } = mockCtx()
    const t = performance.now()
    drawGrid(ctx, params(viewport(wb, { rows: 0, cols: 0 }, { x: 64 * 16000, y: 20 * 1_048_000 })))
    expect(performance.now() - t).toBeLessThan(500)
  })

  it('draws the overlay', () => {
    const { ctx, calls } = mockCtx()
    drawOverlay(ctx, {
      vp: viewport(wb, { rows: 1, cols: 1 }),
      theme: LIGHT_THEME,
      selection: { active: { row: 1, col: 1 }, ranges: [parseRange('A1')!, parseRange('B2:C3')!] },
      showSelection: true,
      showFillHandle: true,
      ants: { range: parseRange('A1:B2')!, phase: 2 },
      refs: [{ range: parseRange('C3:D5')!, color: '#3b78e7' }],
      fillPreview: parseRange('B2:C6')!,
      movePreview: null,
      spill: parseRange('E5:E7')!,
      editing: false,
      activeRange: parseRange('B2')!
    })
    expect(calls.get('strokeRect')).toBeGreaterThan(3)
  })
})
