/** Auditing, selection, paste-options and filter-menu logic without a DOM. Also runs with the document host on. */
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { Workbook } from '@core/model/workbook'
import { formatAddress, formatRange, parseRange } from '@core/model/address'
import * as core from '@core/commands'
import type { FilterChoices } from '@core/commands/filterCriteria'
import { cmd } from '../host/cmd'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { loadSettings } from '../state/settings'
import { goToReference, registerActions } from '../commands/actions'
import { isEnabled, run } from '../commands/registry'
import { selectCell, selectRange } from '../commands/nav'
import { copySelection, pasteClipboard } from '../clipboard/clipboard'
import { registerTableActions } from '../tables/tableActions'
import { buildAxes, type Viewport } from '../grid/layout'
import { checkedFrom, dateTree, dayKey, filterFrom, searchChoices, textKey } from '../filter/filterModel'
import { registerAuditActions } from './auditActions'
import { arrowAt, layoutArrows, otherEnd } from './draw'
import { clampChange, clampIterations } from './FormulaOptions'
import { parsePlace, qualifyRefs, rangeText } from './parts'
import { pasteIsLast, pasteOptionItems } from './PasteOptions'
import { cellRefText, installAuditTracking, loadMarks, markAt, NO_DEPENDENTS, NO_TRACE_ERROR, useAudit } from './state'

registerActions()
registerTableActions()
registerAuditActions()

const R = (s: string) => parseRange(s)!
const at = (s: string) => R(s).start
const sheet = () => useDoc.getState().workbook.sheets[0]
const doc = () => useDoc.getState()
const message = () => { const d = useUi.getState().dialog; return d?.type === 'message' ? d.message : null }
const tick = () => new Promise((r) => setTimeout(r, 0))
const arrows = () => useAudit.getState().arrows.map((a) => `${formatRange(a.from.range)}>${formatAddress(a.to)}`)

function fresh(rows: (string | number | null)[][]): Workbook {
  const wb = new Workbook()
  core.setRangeInputs(wb, wb.sheets[0].id, { row: 0, col: 0 }, rows)
  useUi.setState({ editing: null, dialog: null, clip: null, lastPaste: null })
  doc().setWorkbook(wb)
  return wb
}
let stop = () => {}
beforeEach(() => { stop = installAuditTracking() })
afterEach(() => { stop(); useUi.setState({ dialog: null }) })

describe('tracing', () => {
  it('goes a level deeper each time and comes back a level at a time', () => {
    fresh([[1, '=A1', '=B1', '=C1']])
    selectCell(at('D1'))
    for (const want of [['C1>D1'], ['C1>D1', 'B1>C1'], ['C1>D1', 'B1>C1', 'A1>B1'], ['C1>D1', 'B1>C1', 'A1>B1']]) { run('formulas.tracePrecedents'); expect(arrows()).toEqual(want) }
    run('formulas.removeArrows', 'precedents')
    expect(arrows()).toEqual(['C1>D1', 'B1>C1'])
    selectCell(at('A1'))
    run('formulas.traceDependents')
    expect(arrows()).toHaveLength(3)
    run('formulas.removeArrows')
    expect(arrows()).toEqual([])
    expect(isEnabled('formulas.removeArrows')).toBe(false)
  })

  it('says why nothing is drawn, follows edits and stops when cells move', async () => {
    fresh([[1, '=A1', 5]])
    selectCell(at('C1'))
    run('formulas.traceDependents')
    expect(message()).toBe(NO_DEPENDENTS)
    run('formulas.traceError')
    expect(message()).toBe(NO_TRACE_ERROR)
    useUi.setState({ dialog: null })
    selectCell(at('B1'))
    run('formulas.tracePrecedents')
    cmd.setCellInput(doc().workbook, sheet().id, 0, 1, '=C1+A1')
    await tick()
    expect(arrows().sort()).toEqual(['A1>B1', 'C1>B1'])
    cmd.insertRows(doc().workbook, sheet().id, 0, 1)
    await tick()
    expect(arrows()).toEqual([])
  })
})

describe('arrows on the grid', () => {
  const viewport = (): Viewport => ({ geom: { ...buildAxes(sheet(), 1, doc().layoutVersion), zoom: 1, headerW: 36, headerH: 20, frozenRows: 0, frozenCols: 0 }, width: 800, height: 500, scrollX: 0, scrollY: 0 })

  it('draws ranges as a box, errors red, other sheets with an icon, and finds the end to jump to', () => {
    const wb = fresh([[1, null, '=SUM(A1:A3)'], [0, null, '=1/A2'], [2, null, '=C2']])
    core.addSheet(wb, 'Other')
    const id = wb.sheets[0].id
    const cell = (s: string) => ({ start: at(s), end: at(s) })
    const list = layoutArrows(viewport(), id, [
      { from: { sheetId: id, range: R('A1:A3') }, to: { sheetId: id, ...at('C1') }, error: false, level: 1 },
      { from: { sheetId: id, range: cell('C2') }, to: { sheetId: id, ...at('C3') }, error: true, level: 1 },
      { from: { sheetId: 'x', range: cell('A1') }, to: { sheetId: id, ...at('E9') }, error: false, level: 1 },
      { from: { sheetId: 'x', range: cell('B2') }, to: { sheetId: id, ...at('E9') }, error: false, level: 1 },
      { from: { sheetId: 'x', range: cell('B2') }, to: { sheetId: 'y', ...at('E9') }, error: false, level: 2 }
    ])
    expect(list.map((d) => [d.color, !!d.box, !!d.icon])).toEqual([['blue', true, false], ['red', false, false], ['other', false, true]])
    expect(list[2].fromAt).toHaveLength(2)
    const [a] = list
    const mid = { x: (a.from.x + a.to.x) / 2, y: (a.from.y + a.to.y) / 2 }
    expect(arrowAt(list, mid.x, mid.y + 2)).toBe(a)
    expect(arrowAt(list, mid.x, mid.y + 30)).toBeNull()
    expect(otherEnd(a, a.from.x + 5, a.from.y, id)[0].range).toEqual(R('C1'))
    expect(otherEnd(a, a.to.x - 5, a.to.y, id)[0].range).toEqual(R('A1:A3'))
    const icon = list[2].icon!
    expect(otherEnd(arrowAt(list, icon.x + 3, icon.y + 3)!, icon.x, icon.y, id)).toEqual(list[2].fromAt)
  })
})

describe('error triangles and circular references', () => {
  it('marks the cells asked for and forgets them once they are ignored', () => {
    fresh([["'12", '=1/0']])
    loadMarks(sheet().id, [R('A1:C3')], 'a')
    expect(markAt(sheet().id, at('A1'))?.check).toBe('numberStoredAsText')
    expect(markAt(sheet().id, at('B1'))?.check).toBe('evalError')
    expect(markAt(sheet().id, at('C1'))).toBeUndefined()
    cmd.ignoreErrors(doc().workbook, sheet().id, [R('A1')], 'numberStoredAsText')
    loadMarks(sheet().id, [R('A1:C3')], 'b')
    expect(markAt(sheet().id, at('A1'))).toBeUndefined()
  })

  it('warns once about the first cycle and lists the cells', async () => {
    fresh([[1]])
    const type = async (row: number, text: string) => { cmd.setCellInput(doc().workbook, sheet().id, row, 1, text); await tick() }
    await type(0, '=B1+1')
    expect(message()).toContain('circular references')
    expect(useAudit.getState().circular.map((c) => cellRefText(c))).toEqual(['$B$1'])
    useUi.setState({ dialog: null })
    await type(1, '=B2')
    expect(message()).toBeNull()
    expect(useAudit.getState().circular).toHaveLength(2)
    await type(0, '1')
    await type(1, '1')
    expect(useAudit.getState().circular).toEqual([])
  })

  it('keeps the numbers of iterative calculation within limits', () => {
    expect([clampIterations('0'), clampIterations('40000'), clampIterations('x'), clampChange('-1'), clampChange('0.5')]).toEqual([1, 32767, 100, 0.001, 0.5])
  })

  it('reads the stored rules, defaults for the rest', () => {
    const s = loadSettings({ getItem: () => JSON.stringify({ errorChecking: false, errorRules: { evalError: false, emptyCellReference: true, formula: 'x', nope: true } }) })
    expect(s.errorChecking).toBe(false)
    expect(s.errorRules).toMatchObject({ evalError: false, emptyCellReference: true, formula: true })
    expect(s.errorRules).not.toHaveProperty('nope')
  })
})

describe('going to places', () => {
  it('selects special cells, names, tables and ranges on other sheets', async () => {
    const wb = fresh([['A', 'B'], [1, 'x'], [2, '=A2']])
    core.addSheet(wb, 'My sheet')
    core.createTable(wb, wb.sheets[0].id, R('A1:B3'), { name: 'Orders' })
    core.defineName(wb, { name: 'Spot', formula: "'My sheet'!$C$3" })
    doc().setWorkbook(wb)
    run('edit.selectSpecial', { kind: 'formulas' })
    await tick()
    expect(doc().selection.ranges.map(formatRange)).toEqual(['B3'])
    expect(goToReference('orders')).toBe(true)
    expect(doc().selection.ranges.map(formatRange)).toEqual(['A2:B3'])
    expect(goToReference('spot')).toBe(true)
    expect([doc().workbook.getSheet(doc().activeSheetId)?.name, formatAddress(doc().selection.active)]).toEqual(['My sheet', 'C3'])
    expect(goToReference('nowhere')).toBe(false)
    expect(rangeText(R('A1:B2'))).toBe('$A$1:$B$2')
    expect(rangeText(R('A1'), doc().workbook.sheets[0].id)).toBe('Sheet1!$A$1')
    expect(parsePlace("'My sheet'!$A$1:$B$2")).toEqual({ sheetId: doc().activeSheetId, range: R('A1:B2') })
    expect(parsePlace('no range')).toBeNull()
    expect(qualifyRefs('=SUM($A$1:$A$3)*2')).toBe("=SUM('My sheet'!$A$1:$A$3)*2")
  })
})

describe('paste options', () => {
  const choose = (label: string) => (pasteOptionItems(useUi.getState().lastPaste!).find((i) => !('separator' in i) && (i as { label: string }).label === label) as { action(): void }).action()

  it('replaces the paste with another kind, still as one undo step', async () => {
    fresh([[1, '=A1+1']])
    selectRange(R('A1:B1'))
    await copySelection(false)
    selectCell(at('A3'))
    await pasteClipboard()
    expect(sheet().getCell(2, 1)?.formula).toBe('A3+1')
    choose('Values')
    await tick()
    expect([sheet().getCell(2, 1)?.formula, sheet().getValue(2, 1)]).toEqual([undefined, 2])
    choose('Transpose')
    await tick()
    expect([sheet().getValue(2, 1), sheet().getCell(3, 0)?.formula]).toEqual([null, '#REF!+1'])
    choose('Paste Link')
    await tick()
    expect(sheet().getCell(2, 1)?.formula).toBe('B1')
    run('edit.undo')
    await tick()
    expect([sheet().getValue(2, 0), sheet().getValue(3, 0)]).toEqual([null, null])
    expect(pasteIsLast(doc().workbook)).toBe(false)
  })
})

describe('clearing filters', () => {
  it('offers Clear for an advanced filter too', async () => {
    fresh([['N', null, 'N'], [1, null, '>1'], [2], [3]])
    selectCell(at('A1'))
    expect(isEnabled('data.clearFilter')).toBe(false)
    cmd.advancedFilter(doc().workbook, sheet().id, { range: R('A1:A4'), criteria: { range: R('C1:C2') } })
    await tick()
    expect([...sheet().hiddenRows]).toEqual([1])
    expect(isEnabled('data.clearFilter')).toBe(true)
    run('data.clearFilter')
    await tick()
    expect(sheet().hiddenRows.size).toBe(0)
  })
})

describe('the filter menu list', () => {
  const day = (year: number, month: number, d: number) => ({ year, month, day: d, count: 1, text: `${month}/${d}/${year}` })
  const choices: FilterChoices = {
    values: [{ text: 'open', count: 1, numeric: false }, { text: '', count: 2, numeric: false }], days: [day(2026, 1, 5), day(2026, 1, 9), day(2026, 3, 1), day(2025, 7, 4)],
    kind: 'date', fills: [], fonts: [], icons: []
  } as unknown as FilterChoices

  it('turns ticks into whole years, months and days, and back', () => {
    expect(dateTree(choices.days).map((y) => [y.label, y.children.map((m) => `${m.label} ${m.children.map((d) => d.label)}`)])).toEqual([['2026', ['January 05,09', 'March 01']], ['2025', ['July 04']]])
    const all = checkedFrom(choices, undefined)
    expect(all.size).toBe(6)
    expect(filterFrom(choices, all)).toBeUndefined()
    const some = new Set([...all].filter((k) => k !== dayKey(day(2026, 1, 9)) && k !== textKey('')))
    const f = filterFrom(choices, some)!
    expect(f).toEqual({ values: ['open'], dateGroups: [{ year: 2026, month: 1, day: 5 }, { year: 2026, month: 3 }, { year: 2025 }] })
    expect(checkedFrom(choices, f)).toEqual(some)
    expect(filterFrom(choices, new Set())).toEqual({ values: [] })
  })

  it('searches texts, blanks and dates', () => {
    const found = (q: string) => { const c = searchChoices(choices, q); return [c.values.map((v) => v.text), c.days.map(dayKey)] }
    expect(found('OPE')).toEqual([['open'], []])
    expect(found('blank')).toEqual([[''], []])
    expect(found('march')).toEqual([[], ['d:2026-3-1']])
    expect(found('2025')).toEqual([[], ['d:2025-7-4']])
  })
})
