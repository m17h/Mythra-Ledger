import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { spinHash } from '../../main/crypto/spin'
import { newPasswordCheck, passwordProof, useSpinHash } from '../crypto/passwords'
import * as cmd from '../commands'
import { createEngine } from '../engine'
import { parseRange } from '../model/address'
import { NEEDS_PASSWORD, PROTECTED_CELL, PROTECTED_WORKBOOK } from '../model/protection'
import type { PasswordCheck } from '../model/types'
import { Workbook } from '../model/workbook'
import { executeTool, type ToolContext } from './index'
import { toolRegistry } from './schemas'
import { HIDDEN_FORMULA } from './protectionTool'

const R = (s: string) => parseRange(s)!
let wb: Workbook, id: string, ctx: ToolContext
const call = (name: string, args: unknown = {}) => executeTool(ctx, name, args) as Record<string, unknown>
const refuses = (name: string, args: unknown, text: string | RegExp = PROTECTED_CELL) => expect(() => call(name, args)).toThrow(text)

beforeEach(() => {
  useSpinHash(spinHash)
  wb = new Workbook()
  createEngine(wb)
  id = wb.sheets[0].id
  const a = { row: 0, col: 0 }
  ctx = { wb, activeSheetId: id, selection: { active: a, ranges: [{ start: a, end: a }] }, dirty: true, setActiveSheet: (x) => { ctx.activeSheetId = x }, setSelection: (s) => { ctx.selection = s }, replaceWorkbook: (w) => { ctx.wb = w } }
  cmd.setRangeInputs(wb, id, a, [['Cost', 'Price'], [40, '=A2*1.4142'], [50, '=A3*2']])
  cmd.formatRange(wb, id, R('A2:A3'), { protection: { locked: false } })
  cmd.formatRange(wb, id, R('B2'), { protection: { hidden: true } })
})
afterEach(() => useSpinHash(null))

describe('Claude and protection', () => {
  it('is held to it like the user, and can take off only what has no password', async () => {
    call('protection', { action: 'protect_sheet', allow: ['sort'] })
    expect(call('protection', { action: 'status' })).toMatchObject({ protected: true, allowed: ['select_locked_cells', 'select_unlocked_cells', 'sort'], workbookStructureProtected: false })
    refuses('write_range', { range: 'A1', values: [['x']] })
    call('write_range', { range: 'A2', values: [[41]] })
    expect(wb.sheets[0].getValue(1, 0)).toBe(41)
    refuses('insert_delete', { action: 'insert', axis: 'row', at: 1, count: 1 })
    call('protection', { action: 'unprotect_sheet' })
    expect(wb.sheets[0].props.protection).toBeUndefined()

    cmd.protectSheet(wb, id, cmd.DEFAULT_PERMISSIONS, await newPasswordCheck('test-pass'))
    expect(call('protection', { action: 'status' })).toMatchObject({ protected: 'with a password' })
    refuses('protection', { action: 'unprotect_sheet' }, /Only the user can remove it/)
    // Not even with the password: the tool does not take one.
    refuses('protection', { action: 'unprotect_sheet', password: 'test-pass' }, /Only the user can remove it|Unrecognized/)
    expect(wb.sheets[0].props.protection?.enabled).toBe(true)
    expect(() => cmd.setSheetProps(wb, id, { protection: undefined }, { origin: 'claude' })).toThrow(NEEDS_PASSWORD)
  })

  it('keeps the structure of a protected workbook', async () => {
    call('protection', { action: 'protect_workbook' })
    refuses('sheet_operation', { action: 'add', name: 'New' }, PROTECTED_WORKBOOK)
    call('protection', { action: 'unprotect_workbook' })
    cmd.protectWorkbook(wb, await newPasswordCheck('test-pass'))
    refuses('protection', { action: 'unprotect_workbook' }, /Only the user can remove it/)
    refuses('sheet_operation', { action: 'rename', name: 'New' }, PROTECTED_WORKBOOK)
  })

  it('never sees a hidden formula, nor anything of a password', async () => {
    const check = await newPasswordCheck('test-pass') as { hash: string; salt: string } & PasswordCheck
    cmd.setEditRanges(wb, id, [{ name: 'Inputs', ranges: [R('A2:A3')], password: check }])
    cmd.protectSheet(wb, id, cmd.DEFAULT_PERMISSIONS, check)
    const read = JSON.stringify([
      call('read_range', { range: 'A1:B3' }), call('get_workbook_overview', {}), call('protection', { action: 'status' }), call('find', { text: '1.4142', in: 'formulas' }),
      call('trace_formula', { cell: 'B2', direction: 'precedents' }), call('trace_formula', { cell: 'A2', direction: 'dependents' })
    ])
    expect(read).toContain(HIDDEN_FORMULA)
    expect(read).toContain('A3*2')
    expect(read).not.toMatch(/1\.4142/)
    expect(read).toContain('needsPassword')
    for (const secret of [check.hash, check.salt, 'test-pass']) expect(read).not.toContain(secret)
    expect(await passwordProof(check, 'test-pass')).toBe(check.hash)
  })

  it('offers no way to pass a password', () => {
    const tool = toolRegistry.protection
    expect(Object.keys(tool.schema.shape)).toEqual(['sheet', 'action', 'allow', 'name', 'range'])
    expect(tool.description).toContain('Passwords cannot be set')
  })
})
