import { describe, expect, it } from 'vitest'
import { parseAction, runAction } from '@core/actions'
import { Workbook } from '@core/model'
import { chatSteps, hasSteps, type DoneCall } from './chatSteps'

const call = (tool: string, args: Record<string, unknown>, result: Record<string, unknown> = {}): DoneCall => ({ tool, args, result, done: true })
const write = (range: string, value: unknown) => call('write_range', { range, values: [[value]] })

describe('saving what Claude did', () => {
  it('leaves out what only looked, failed, was not finished or was undone', () => {
    const r = chatSteps([
      call('read_range', { range: 'A1:B2' }), call('find', { query: 'x' }), write('A1', 1),
      { ...write('B1', 2), error: 'no' }, { ...write('C1', 3), done: false }, write('D1', 4), call('undo', {}),
    ])
    expect(r).toEqual({ steps: [{ tool: 'write_range', args: { range: 'A1', values: [[1]] } }], cannot: [] })
  })
  it('has nothing to save after an answer that only looked', () => {
    expect(hasSteps([call('read_range', { range: 'A1' }), call('undo', {}), { ...write('A1', 1), error: 'no' }])).toBe(false)
    expect(hasSteps([write('A1', 1)])).toBe(true)
  })
  it('takes the operations of one call apart', () => {
    const r = chatSteps([call('apply_operations', { operations: [{ tool: 'write_range', args: { range: 'A1', values: [[1]] } }, { tool: 'read_range', args: { range: 'A1' } }, { tool: 'write_range', args: { range: 'A2', values: [[2]] } }] }, { results: [{}, {}, {}] })])
    expect(r.steps.map((s) => s.args.range)).toEqual(['A1', 'A2'])
  })
  it('names what a step made for the steps after it, so they find the new one in the next run', () => {
    const r = chatSteps([
      write('A1', 'City'), write('A2', 'Basel'),
      call('chart', { action: 'add', variant: 'bar', dataRange: 'A1:B3' }, { id: 'ch-77' }),
      call('chart', { action: 'update', id: 'ch-77', data: { title: 'Units' } }),
      call('chart', { action: 'add', variant: 'line', dataRange: 'A1:B3' }, { id: 'ch-78' }),
    ])
    expect(r.cannot).toEqual([])
    expect(r.steps[2].as).toBe('Chart 1')
    expect(r.steps[3].args.id).toBe('{Chart 1}')
    expect(r.steps[4].as).toBeUndefined()
    const wb = new Workbook()
    runAction(wb, { action: parseAction({ name: 'x', steps: r.steps }), values: {}, origin: 'user', author: 'Me' }, { activeSheetId: wb.sheets[0].id, selection: { active: { row: 0, col: 0 }, ranges: [] } })
    expect(JSON.stringify(wb.sheets[0].props)).toContain('Units')
  })
  it('says what cannot be a step', () => {
    const r = chatSteps([write('A1', 1), call('action', { action: 'run', name: 'Other' }), call('protection', { action: 'protect_workbook' })])
    expect(r.steps.map((s) => s.tool)).toEqual(['write_range', 'protection'])
    expect(r.cannot).toEqual(['action'])
  })
})
