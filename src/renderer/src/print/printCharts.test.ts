import { describe, expect, it } from 'vitest'
import { setRangeInputs } from '@core/commands'
import { addChartSheet } from '@core/commands/charts'
import { addChart } from '@core/commands/objects'
import { setPrintSettings } from '@core/commands/print'
import { chartFromRange } from '@core/charts/fromRange'
import { parseRange } from '@core/model/address'
import { Workbook } from '@core/model/workbook'
import { buildJob, pageCharts, pageSizes, pagesInRange, renderPage } from './printRender'

function book() {
  const wb = new Workbook(), s = wb.sheets[0]
  setRangeInputs(wb, s.id, { row: 0, col: 0 }, [['Month', 'Sales'], ['Jan', 10], ['Feb', 30], ['Mar', 20]])
  const def = { ...chartFromRange(wb, s, parseRange('A1:B4')!, 'column'), title: 'Sales by month' }
  return { wb, s, def }
}
const at = (row: number, col: number) => ({ from: { row, col, dx: 0, dy: 0 }, to: { row: row + 15, col: col + 7, dx: 0, dy: 0 } })
const rc = (wb: Workbook, total: number) => ({ wb, fileName: 'Book1', filePath: null, total })

describe('charts on paper', () => {
  it('prints a chart over the cells, in light colours whatever the theme', () => {
    const { wb, s, def } = book()
    addChart(wb, s.id, { ...def, anchor: at(1, 3) })
    const job = buildJob(wb, s.id, [], { what: 'active' }), pages = pagesInRange(job)
    const html = pages.map((p) => renderPage(p, rc(wb, job.total))).join('')
    expect(html).toContain('<svg')
    expect(html).toContain('Sales by month')
    expect(html).not.toContain('var(--')
    expect(html).not.toContain('data-el')
  })

  it('shows a chart across a page break on both pages, each with its own clip', () => {
    const { wb, s, def } = book()
    addChart(wb, s.id, { ...def, type: 'line', anchor: at(1, 0) })
    setPrintSettings(wb, s.id, { paperSize: '1', rowBreaks: [8] })
    const job = buildJob(wb, s.id, [], { what: 'active' }), pages = pagesInRange(job).filter((p) => pageCharts(p).length)
    expect(pages.length).toBe(2)
    const html = pages.map((p) => renderPage(p, rc(wb, job.total)))
    expect(html.every((h) => h.includes('Sales by month'))).toBe(true)
    const ids = html.flatMap((h) => [...h.matchAll(/<clipPath id="([^"]+)"/g)].map((m) => m[1]))
    expect(new Set(ids).size).toBe(ids.length)
  })

  it('puts a chart sheet on one landscape page, and in the order of the tabs', () => {
    const { wb, s, def } = book()
    const { sheetId } = addChartSheet(wb, def, { before: s.id })
    const alone = buildJob(wb, sheetId, [], { what: 'active' })
    expect(alone.total).toBe(1)
    expect(pageSizes(pagesInRange(alone))[0].width).toBeGreaterThan(pageSizes(pagesInRange(alone))[0].height)
    expect(renderPage(pagesInRange(alone)[0], rc(wb, 1))).toContain('Sales by month')
    const whole = buildJob(wb, s.id, [], { what: 'workbook' })
    expect(pagesInRange(whole).map((p) => p.sheet.name)).toEqual(['Chart1', 'Sheet1'])
    setPrintSettings(wb, sheetId, { orientation: 'portrait' })
    const upright = pageSizes(pagesInRange(buildJob(wb, sheetId, [], { what: 'active' })))[0]
    expect(upright.height).toBeGreaterThan(upright.width)
  })

  it('prints only the selected chart when asked', () => {
    const { wb, s, def } = book(), id = addChart(wb, s.id, { ...def, anchor: at(1, 3) })
    const job = buildJob(wb, s.id, [parseRange('A1:B4')!], { what: 'selection', chartId: id })
    expect(job.total).toBe(1)
    const html = renderPage(pagesInRange(job)[0], rc(wb, 1))
    expect(html).toContain('Sales by month')
    expect(html).not.toContain('pp-cell')
  })
})
