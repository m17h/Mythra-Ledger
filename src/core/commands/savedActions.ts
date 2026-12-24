/** The saved actions kept in a workbook (core/actions). Running them is core/actions/run.ts. */
import { ACTION_LIMITS, type SavedAction } from '../actions/types'
import { parseAction } from '../actions/validate'
import type { Workbook } from '../model/workbook'
import type { CmdOpts } from './index'

/** Adds an action, or replaces the one with its id. Returns the action as it is kept. */
export function saveAction(wb: Workbook, raw: SavedAction, opts?: CmdOpts): SavedAction {
  const action = parseAction(raw), list = wb.props.actions ?? [], at = list.findIndex((a) => a.id === action.id)
  if (list.some((a) => a.id !== action.id && a.name.toLowerCase() === action.name.toLowerCase())) throw new Error(`This workbook already has an action called “${action.name}”.`)
  const next = at < 0 ? [...list, action] : list.map((a, i) => (i === at ? action : a))
  if (next.length > ACTION_LIMITS.actions || JSON.stringify(next).length > ACTION_LIMITS.total) throw new Error('This workbook has too many saved actions.')
  wb.transact(opts?.label ?? (at < 0 ? 'Add Action' : 'Edit Action'), () => wb.setWorkbookProps({ ...wb.props, actions: next }), opts?.origin)
  return action
}

export function deleteAction(wb: Workbook, id: string, opts?: CmdOpts): void {
  const list = wb.props.actions ?? [], next = list.filter((a) => a.id !== id)
  if (next.length === list.length) throw new Error('This action no longer exists.')
  wb.transact(opts?.label ?? 'Delete Action', () => { const { actions: _gone, ...rest } = wb.props; wb.setWorkbookProps(next.length ? { ...rest, actions: next } : rest) }, opts?.origin)
}
