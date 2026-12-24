import { describe, expect, it } from 'vitest'
import { setCellInput } from '../commands'
import { createEngine } from '../engine'
import { parseAddress } from '../model/address'
import { Workbook } from '../model/workbook'
import { executeTool, type ToolContext } from './index'

function setup(cells: Record<string, string> = {}) {
  const wb = new Workbook()
  createEngine(wb)
  const a = { row: 0, col: 0 }, s = wb.sheets[0]
  const ctx: ToolContext = {
    wb, activeSheetId: s.id, selection: { active: a, ranges: [{ start: a, end: a }] }, dirty: true,
    setActiveSheet: (id) => { ctx.activeSheetId = id }, setSelection: (x) => { ctx.selection = x }, replaceWorkbook: (w) => { ctx.wb = w }
  }
  const at = (ref: string) => parseAddress(ref)!
  for (const [ref, raw] of Object.entries(cells)) setCellInput(wb, s.id, at(ref).row, at(ref).col, raw)
  const call = (name: string, args: unknown = {}) => executeTool(ctx, name, args) as Record<string, any>
  const value = (ref: string) => s.getValue(at(ref).row, at(ref).col)
  /** The state after one undo is the one before the call. */
  const once = (name: string, args: unknown) => { const token = wb.historyToken, r = call(name, args); wb.undo(); expect(wb.historyToken).toBe(token); wb.redo(); return r }
  return { wb, s, call, once, value, style: (ref: string) => wb.styles.get(s.styleIdAt(at(ref).row, at(ref).col)) }
}
const values = (t: ReturnType<typeof setup>, ...refs: string[]) => refs.map(t.value)

describe('clean_data', () => {
  it('removes duplicate rows and keeps the header', () => {
    const t = setup({ A1: 'Name', B1: 'City', A2: 'Al', B2: 'Rome', A3: 'Bo', B3: 'Rome', A4: 'al', B4: 'Rome' })
    expect(t.once('clean_data', { action: 'remove_duplicates', range: 'A1:B4', hasHeader: true })).toMatchObject({ range: 'A1:B4', message: 'Removed 1 duplicate row(s); 2 remain' })
    expect(values(t, 'A2', 'A3', 'A4')).toEqual(['Al', 'Bo', null])
    t.call('clean_data', { action: 'remove_duplicates', range: 'A1:B4', columns: ['B'], hasHeader: true })
    expect(values(t, 'A2', 'A3')).toEqual(['Al', null])
    expect(() => t.call('clean_data', { action: 'remove_duplicates', range: 'A1:B4', columns: ['D'] })).toThrow('outside')
    expect(() => t.call('clean_data', { action: 'remove_duplicates', range: 'F1:G4' })).toThrow('no data')
  })
  it('splits texts and fills from an example', () => {
    const t = setup({ A1: 'a;1', A2: 'b;2', D1: 'Ann Lee', D2: 'Bob Ray', D3: 'Cy Fox', E1: 'Lee' })
    t.once('clean_data', { action: 'text_to_columns', range: 'A:A', delimiter: ';' })
    expect(values(t, 'A1', 'B1', 'A2', 'B2')).toEqual(['a', 1, 'b', 2])
    t.once('clean_data', { action: 'flash_fill', range: 'E2' })
    expect(values(t, 'E2', 'E3')).toEqual(['Ray', 'Fox'])
  })
})

describe('fill, format_range, sheet view and recalculate', () => {
  it('continues series and fills formats only', () => {
    const t = setup({ A1: '1', A2: '3', C1: 'Mon' })
    t.once('fill', { source: 'A1:A2', range: 'A1:A5', mode: 'auto' })
    expect(values(t, 'A3', 'A5')).toEqual([5, 9])
    t.call('fill', { source: 'C1', range: 'C1:C3', mode: 'auto' })
    expect(values(t, 'C2', 'C3')).toEqual(['Tue', 'Wed'])
    t.call('format_range', { range: 'A1', style: { font: { bold: true } } })
    t.call('fill', { source: 'A1', range: 'A1:A3', mode: 'copy', what: 'formats' })
    expect([t.value('A2'), t.style('A3').font?.bold]).toEqual([3, true])
  })
  it('takes single settings away', () => {
    const t = setup({ A1: 'x' })
    t.call('format_range', { range: 'A1', style: { font: { bold: true, italic: true }, fill: { color: '#FF0000' }, numberFormat: '0.00' } })
    t.once('format_range', { range: 'A1', style: { font: { underline: 'single' } }, clear: ['font.bold', 'fill', 'numberFormat'] })
    const s = t.style('A1')
    expect([s.font?.bold ?? false, s.font?.italic, !!s.font?.underline, s.fill?.color, s.numberFormat ?? 'General']).toEqual([false, true, true, undefined, 'General'])
    expect(() => t.call('format_range', { range: 'A1', clear: ['nonsense'] })).toThrow()
    expect(() => t.call('format_range', { range: 'A1' })).toThrow()
  })
  it('sets gridlines, headings and zoom', () => {
    const t = setup()
    t.call('sheet_operation', { action: 'view', gridlines: false, headings: false, zoom: 80 })
    expect([t.s.props.showGridlines, t.s.props.showHeaders, t.s.props.zoom]).toEqual([false, false, 0.8])
    expect(() => t.call('sheet_operation', { action: 'view' })).toThrow()
    t.call('sheet_operation', { action: 'view', outlineSymbols: false })
    expect(t.s.props.hideOutline).toBe(true)
    t.call('sheet_operation', { action: 'view', outlineSymbols: true })
    expect(t.s.props.hideOutline).toBeUndefined()
  })
  it('changes how the workbook calculates', () => {
    const t = setup({ A1: '=A1+1' })
    t.call('recalculate', { mode: 'manual', iterative: { enabled: true, maxIterations: 5 } })
    expect(t.wb.props).toMatchObject({ calcMode: 'manual', iterativeCalc: { enabled: true, maxIterations: 5 } })
  })
  it('moves cells with paste_special cut, and formulas follow', () => {
    const t = setup({ A1: '7', B1: '=A1' })
    t.once('paste_special', { source: 'A1', range: 'C3', cut: true })
    expect([t.value('A1'), t.value('C3'), t.s.getCell(0, 1)?.formula?.replace('=', '')]).toEqual([null, 7, 'C3'])
  })
})

describe('sparkline', () => {
  it('adds, changes, lists and clears', () => {
    const t = setup({ A1: '1', B1: '2', C1: '3' })
    t.once('sparkline', { action: 'add', range: 'D1', data: 'A1:C1', type: 'column', look: { color: '#00AA00', highPoint: true } })
    t.once('sparkline', { action: 'update', range: 'D1', type: 'line', look: { highPoint: false, minAxis: 0 } })
    const { items } = t.call('sparkline', { action: 'list' })
    expect(items).toMatchObject([{ type: 'line', color: '#00AA00', highPoint: false, minAxis: 0, count: 1, cells: [{ cell: 'D1' }] }])
    expect(() => t.call('sparkline', { action: 'update', range: 'D1', look: { sparkle: true } })).toThrow()
    t.once('sparkline', { action: 'clear', range: 'D1' })
    expect(() => t.call('sparkline', { action: 'clear', range: 'D1' })).toThrow('no sparklines')
  })
})

describe('page_setup', () => {
  it('reads back what was set, and takes settings away', () => {
    const t = setup({ A1: 'x' })
    const data = { orientation: 'landscape', paper: 'A4', fitToWidth: 1, fitToHeight: 0, margins: { left: 0.5 }, printArea: 'A1:F40,H1:I9', titleRows: '1:2', titleColumns: 'A', rowBreaks: [21], columnBreaks: ['D'], header: '&C&A', gridlines: true }
    t.once('page_setup', { data })
    expect(t.call('page_setup', { action: 'get' })).toMatchObject({ ...data, margins: { left: 0.5, right: expect.any(Number) }, titleColumns: 'A:A' })
    t.once('page_setup', { data: { scale: 80, printArea: null, header: null, rowBreaks: null } })
    const now = t.call('page_setup', { action: 'get' })
    expect(now).toMatchObject({ scale: 80, orientation: 'landscape' })
    for (const k of ['fitToWidth', 'printArea', 'header', 'rowBreaks']) expect(now).not.toHaveProperty(k)
  })
  it.each([[{}], [{ bogus: 1 }], [{ bogus: null }], [{ paper: 'Papyrus' }], [{ titleRows: 'A:B' }], [{ scale: 5 }]])('refuses %o', (data) => {
    const t = setup(), token = t.wb.historyToken
    expect(() => t.call('page_setup', { data })).toThrow()
    expect(t.wb.historyToken).toBe(token)
  })
})

describe('tools of the window', () => {
  it.each(['data_source', 'action', 'version_history'])('%s does not run on the document alone', (name) => expect(() => setup().call(name, { action: 'list' })).toThrow('app window'))
})
