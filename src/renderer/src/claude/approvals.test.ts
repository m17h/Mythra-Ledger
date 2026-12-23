import { afterEach, expect, it, vi } from 'vitest'
import { cancelApprovals, needsApproval, requestApproval, resolveApproval, useApprovals } from './approvals'
afterEach(() => { cancelApprovals(); vi.useRealTimers() })
it('identifies destructive operations including batch members', () => {
  expect(needsApproval('clear_range', {})).toBe(true)
  expect(needsApproval('merge_cells', { mode: 'unmerge' })).toBe(false)
  expect(needsApproval('sheet_operation', { action: 'delete' })).toBe(true)
  expect(needsApproval('apply_operations', { operations: [{ tool: 'replace', args: {} }] })).toBe(true)
  expect(needsApproval('write_range', {})).toBe(false)
  expect(needsApproval('consolidate', { overwrite: true })).toBe(true)
  expect(needsApproval('analysis_tool', { overwrite: false })).toBe(false)
})
it('requires a real renderer decision, never a model-provided consent flag', async () => {
  const pending = requestApproval({ requestId: 'x', sessionId: 's', tool: 'clear_range', args: { confirmed: true, range: 'A1:B3' }, deadline: Date.now() + 60000 })
  expect(useApprovals.getState().items).toHaveLength(1); resolveApproval('x', false); expect(await pending).toBe(false)
  expect(useApprovals.getState().items).toHaveLength(0)
})
it('expires safely and supports stop/new-document cancellation', async () => {
  vi.useFakeTimers()
  const pending = requestApproval({ requestId: 'x', sessionId: 's', tool: 'clear_range', args: {}, deadline: Date.now() + 1000 })
  await vi.advanceTimersByTimeAsync(1001); expect(await pending).toBe(false)
  const pending2 = requestApproval({ requestId: 'y', sessionId: 's', tool: 'clear_range', args: {}, deadline: Date.now() + 10000 })
  cancelApprovals(); expect(await pending2).toBe(false)
})
