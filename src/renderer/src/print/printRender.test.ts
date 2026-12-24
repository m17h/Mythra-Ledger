import { describe, expect, it } from 'vitest'
import { Workbook } from '@core/model/workbook'
import { setRangeInputs, formatRange, mergeCells, addSheet, insertCheckboxes, addComment, setNote, showNotes } from '@core/commands'
import { addShape } from '@core/commands/objects'
import { newShape } from '@core/shapes/make'
import { setPrintSettings } from '@core/commands/print'
import { parseRange } from '@core/model/address'
import { buildJob, jobPage, pageSizes, pagesInRange, rangeCount, renderPage } from './printRender'
import { checkJobSize, CONFIRM_PAGES, MAX_PAGES } from './printJob'
import { MAX_COLS, MAX_ROWS } from '@core/model/address'

const all = (job: ReturnType<typeof buildJob>) => pagesInRange(job)

function book() {
  const wb = new Workbook(), s = wb.sheets[0]
  const rows: (string | number)[][] = [['Name', 'Amount']]
  for (let i = 1; i <= 100; i++) rows.push([`Row ${i}`, i * 1.5])
  setRangeInputs(wb, s.id, { row: 0, col: 0 }, rows)
  formatRange(wb, s.id, parseRange('B2:B101')!, { numberFormat: '#,##0.00' })
  formatRange(wb, s.id, parseRange('A1:B1')!, { font: { bold: true }, fill: { color: '#FFFF00' }, border: { bottom: { style: 'thin' } } })
  return { wb, s }
}

describe('print rendering', () => {
  it('numbers pages across the job and honours the page range', () => {
    const { wb, s } = book()
    setPrintSettings(wb, s.id, { paperSize: '1', firstPageNumber: 3 })
    const job = buildJob(wb, s.id, [], { what: 'active' })
    expect(job.total).toBe(3)
    expect(all(job).map((p) => p.number)).toEqual([3, 4, 5])
    expect(pagesInRange(job, 2, 9).map((p) => p.number)).toEqual([4, 5])
    expect(pageSizes(all(job))).toEqual([{ key: '1-portrait', width: 8.5, height: 11 }])
  })
  it('renders formatted values, styles, titles, headers/footers and gridlines', () => {
    const { wb, s } = book()
    setPrintSettings(wb, s.id, { paperSize: '1', printTitlesRows: [0, 0], header: '&L&A&RPage &P of &N', footer: '&C&F', gridlines: true })
    const job = buildJob(wb, s.id, [], { what: 'active' })
    const rc = { wb, fileName: 'Report.xlsx', filePath: null, total: job.total }
    const first = renderPage(all(job)[0], rc), second = renderPage(all(job)[1], rc)
    expect(first).toContain('Sheet1')
    expect(first).toContain('Page 1 of 3')
    expect(first).toContain('Report.xlsx')
    expect(first).toContain('1.50')
    expect(first).toContain('background:#FFFF00')
    expect(first).toContain('font-weight:bold')
    expect(first).toContain('pp-gv')
    // Title row repeated on page 2, first data row of page 2 follows it.
    expect(second).toContain('>Name<')
    expect(second).toContain('Page 2 of 3')
    expect(first.match(/>Name</g)?.length).toBe(1)
  })
  it('prints comments and notes on pages at the end, or the shown notes where they are', () => {
    const { wb, s } = book()
    addComment(wb, s.id, { row: 1, col: 0 }, { id: '{00000000-0000-4000-8000-000000000001}', author: 'Ann', text: 'Is <this> right?', date: '2026-01-01T10:00:00Z' })
    setNote(wb, s.id, { row: 4, col: 6 }, 'Outside the cells', 'Bo')
    const html = () => { const job = buildJob(wb, s.id, [], { what: 'active' }); return all(job).map((p) => renderPage(p, { wb, fileName: 'Book1', filePath: null, total: job.total })) }
    const plain = html()
    expect(plain.join('')).not.toContain('right?')
    setPrintSettings(wb, s.id, { comments: 'atEnd', footer: '&CPage &P of &N' })
    const end = html()
    expect(end).toHaveLength(plain.length + 1)
    expect(end[end.length - 1]).toContain('Is &lt;this&gt; right?')
    expect(end[end.length - 1]).toContain(`Page ${end.length} of ${end.length}`)
    setPrintSettings(wb, s.id, { comments: 'asDisplayed' })
    expect(html().join('')).not.toContain('Outside the cells')
    showNotes(wb, s.id, [{ row: 4, col: 6 }], true)
    const shown = html().join('')
    expect(shown).toContain('Outside the cells')
    expect(shown).not.toContain('right?')
  })
  it('escapes cell text and renders merged cells once', () => {
    const wb = new Workbook(), s = wb.sheets[0]
    setRangeInputs(wb, s.id, { row: 0, col: 0 }, [['<b>&"x"', null, null]])
    mergeCells(wb, s.id, parseRange('A1:C1')!)
    const job = buildJob(wb, s.id, [], { what: 'active' })
    const html = renderPage(all(job)[0], { wb, fileName: 'Book1', filePath: null, total: 1 })
    expect(html).toContain('&lt;b&gt;&amp;&quot;x&quot;')
    expect(html).not.toContain('<b>')
    expect(html.match(/pp-cell/g)?.length).toBe(1)
  })
  it('prints checkboxes with their ticks, and shapes with text; not those marked as not printed', () => {
    const wb = new Workbook(), s = wb.sheets[0]
    setRangeInputs(wb, s.id, { row: 0, col: 0 }, [[true], [false]])
    insertCheckboxes(wb, s.id, [parseRange('A1:A2')!])
    formatRange(wb, s.id, parseRange('A1')!, { font: { color: '#C00000' } })
    addShape(wb, s.id, { ...newShape('star5')!, text: { paras: [{ runs: [{ text: 'On <paper>' }] }] } }, { x: 100, y: 60, w: 90, h: 90 })
    addShape(wb, s.id, { ...newShape('rect')!, noPrint: true, text: { paras: [{ runs: [{ text: 'Only here' }] }] } }, { x: 200, y: 60, w: 90, h: 90 })
    const html = all(buildJob(wb, s.id, [], { what: 'active' })).map((p) => renderPage(p, { wb, fileName: 'Book1', filePath: null, total: 1 })).join('')
    expect(html.match(/aria-label="(Checked|Unchecked)"/g)).toEqual(['aria-label="Checked"', 'aria-label="Unchecked"'])
    expect(html).toContain('stroke="#ffffff" stroke-width="10"')
    expect(html).toContain('On &lt;paper&gt;')
    expect(html).not.toContain('Only here')
    // Ink for a dark sheet is for the screen.
    expect(html).not.toMatch(/\$\{|undefined|NaN|--shape-ink,#000000/)
  })

  it('prints only the selection when asked', () => {
    const { wb, s } = book()
    const job = buildJob(wb, s.id, [parseRange('A5:B6')!], { what: 'selection' })
    expect(all(job)).toHaveLength(1)
    expect(all(job)[0].page).toMatchObject({ rows: [4, 5], cols: [0, 1] })
  })
})

describe('print jobs at scale and print options (review fixes)', () => {
  it('builds a whole-sheet print area lazily and refuses impossible jobs before rendering', () => {
    const wb = new Workbook(), s = wb.sheets[0]
    setRangeInputs(wb, s.id, { row: 0, col: 0 }, [['x']])
    setPrintSettings(wb, s.id, { paperSize: '1', printArea: { start: { row: 0, col: 0 }, end: { row: MAX_ROWS - 1, col: MAX_COLS - 1 } } })
    const job = buildJob(wb, s.id, [], { what: 'active' })
    expect(job.total).toBeGreaterThan(30_000_000)
    expect(checkJobSize(rangeCount(job))).toBe('tooBig')
    expect(rangeCount(job, 5, 9)).toBe(5)
    expect(pagesInRange(job, 5, 9).map((p) => p.number)).toEqual([5, 6, 7, 8, 9])
    expect(pagesInRange(job, 1, undefined, 3)).toHaveLength(3)
    expect(jobPage(job, job.total - 1)?.number).toBe(job.total)
    expect([checkJobSize(0), checkJobSize(CONFIRM_PAGES), checkJobSize(CONFIRM_PAGES + 1), checkJobSize(MAX_PAGES + 1)]).toEqual(['empty', 'ok', 'confirm', 'tooBig'])
  })
  it('a whole-sheet selection prints only the content', () => {
    const { wb, s } = book()
    const job = buildJob(wb, s.id, [{ start: { row: 0, col: 0 }, end: { row: MAX_ROWS - 1, col: MAX_COLS - 1 } }], { what: 'selection' })
    expect(job.total).toBe(3)
  })
  it('numbers pages across sheets, restarting at a sheet\'s first page number', () => {
    const { wb, s } = book()
    setPrintSettings(wb, s.id, { paperSize: '1' })
    addSheet(wb, 'Second')
    const two = wb.sheets[1]
    setRangeInputs(wb, two.id, { row: 0, col: 0 }, [['x']])
    expect(all(buildJob(wb, s.id, [], { what: 'workbook' })).map((p) => [p.sheet.name, p.number, p.firstOfSheet])).toEqual([['Sheet1', 1, true], ['Sheet1', 2, false], ['Sheet1', 3, false], ['Second', 4, true]])
    setPrintSettings(wb, two.id, { firstPageNumber: 10 })
    expect(all(buildJob(wb, s.id, [], { what: 'workbook' })).map((p) => p.number)).toEqual([1, 2, 3, 10])
  })
  it('applies "align with page margins" and "scale with document" to headers and footers', () => {
    const { wb, s } = book()
    setPrintSettings(wb, s.id, { paperSize: '1', scale: 50, header: '&C&14Title', margins: { top: 0.75, bottom: 0.75, left: 2, right: 2, header: 0.3, footer: 0.3 } })
    const job = buildJob(wb, s.id, [], { what: 'active' })
    const rc = { wb, fileName: 'B', filePath: null, total: job.total }
    const on = renderPage(all(job)[0], rc)
    expect(on).toContain('left:192px;right:192px')
    expect(on).toContain('font-size:7pt')
    setPrintSettings(wb, s.id, { hfAlignWithMargins: false, hfScaleWithDoc: false })
    const off = renderPage(all(buildJob(wb, s.id, [], { what: 'active' }))[0], rc)
    expect(off).toContain('left:67.2px;right:67.2px')
    expect(off).toContain('font-size:14pt')
  })
  it('recomputes conditional formats after the data changes (no stale cache)', () => {
    const wb = new Workbook(), s = wb.sheets[0]
    setRangeInputs(wb, s.id, { row: 0, col: 0 }, [[1], [5], [3]])
    wb.transact('cf', () => wb.setSheetProp(s.id, 'conditionalFormats', [{ id: 'c', priority: 1, ranges: [parseRange('A1:A3')!], rules: [{ type: 'top10', rank: 1, style: { fill: { color: '#FF0000' } } }] }]))
    const page = () => all(buildJob(wb, s.id, [], { what: 'active' }))[0]
    const red = (html: string) => (html.match(/background:#FF0000/g) ?? []).length
    const first = renderPage(page(), { wb, fileName: 'B', filePath: null, total: 1, version: 1 })
    expect(red(first)).toBe(1)
    setRangeInputs(wb, s.id, { row: 0, col: 0 }, [[9]])
    const second = renderPage(page(), { wb, fileName: 'B', filePath: null, total: 1, version: 2 })
    expect(red(second)).toBe(1)
    // Top 1 was A2 (5); after the edit it is A1 (9). A stale cache would still colour A2.
    expect(first).toContain('top:20px;width:64px;height:20px;background:#FF0000')
    expect(second).toContain('top:0px;width:64px;height:20px;background:#FF0000')
  })
})
