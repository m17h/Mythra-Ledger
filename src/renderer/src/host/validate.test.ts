import { describe, expect, it } from 'vitest'
import { LIMITS, validateRequest } from './validate'

const ctx = { sheetId: 's1', selection: { active: { row: 0, col: 0 }, ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }] } }
const ok = (r: unknown, inProcess = false) => () => validateRequest(r, { inProcess })

describe('DocumentHost request validation', () => {
  it('accepts well-formed requests', () => {
    expect(ok({ type: 'ping' })).not.toThrow()
    expect(ok({ type: 'batch', epoch: 1, cmdId: 3, label: 'Edit', origin: 'user', history: 'normal', calls: [['cmd', 'setCellInput', 's1', 0, 0, 'x']], ...ctx })).not.toThrow()
    expect(ok({ type: 'tiles', epoch: 1, sheetId: 's1', keys: [[0, 0], [1, 2]] })).not.toThrow()
    expect(ok({ type: 'adopt', epoch: 1, wb: {} }, true)).not.toThrow()
  })
  it('rejects unknown types, bad fields and oversized payloads', () => {
    expect(ok(null)).toThrow(/unknown request type/)
    expect(ok({ type: 'nope' })).toThrow(/unknown request type/)
    expect(ok({ type: 'undo', epoch: -1, cmdId: 1 })).toThrow(/epoch/)
    expect(ok({ type: 'op', epoch: 1, cmdId: 1, name: 'sortBy', sheetId: 's1', selection: { active: 'A1', ranges: [] } })).toThrow(/selection/)
    expect(ok({ type: 'tiles', epoch: 1, sheetId: 's1', keys: Array.from({ length: LIMITS.tileKeys + 1 }, () => [0, 0]) })).toThrow(/tiles/)
    expect(ok({ type: 'tiles', epoch: 1, sheetId: 's1', keys: [[-1, 0]] })).toThrow(/tile key/)
    expect(ok({ type: 'viewport', epoch: 1, sheetId: 's1', rects: Array.from({ length: LIMITS.rects + 1 }, () => ({ tr0: 0, tr1: 0, tc0: 0, tc1: 0 })) })).toThrow(/viewport/)
    expect(ok({ type: 'batch', epoch: 1, cmdId: 3, label: 'x', origin: 'user', history: 'normal', calls: [[1, 2]], ...ctx })).toThrow(/recorded call/)
    expect(ok({ type: 'tool', epoch: 1, cmdId: 1, tool: 'write_range', args: {}, dirty: false, cancelSlot: 99_999, ...ctx })).toThrow(/cancel slot/)
    expect(ok({ type: 'load', epoch: 1, kind: 'exe' })).toThrow(/load kind/)
    // A Workbook object can't arrive from another thread.
    expect(ok({ type: 'adopt', epoch: 1, wb: {} }, false)).toThrow(/in-process/)
  })
})
