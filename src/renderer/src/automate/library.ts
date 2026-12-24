/**
 * Where saved actions are kept: in the app (this computer, all workbooks) or in the workbook, and
 * which actions of workbooks the user has allowed to run. What is in the app was made, imported or
 * confirmed here; an action that came with a workbook asks before its first run (RunDialog.tsx).
 */
import { create } from 'zustand'
import { ACTION_LIMITS, actionHash, parseAction, parseActions, runsAction, type SavedAction } from '@core/actions'
import * as core from '@core/commands'
import type { Workbook } from '@core/model/workbook'
import { docCall } from '../host/route'
import { useDoc } from '../state/doc'

export type Place = 'workbook' | 'app'
export interface Kept { place: Place; action: SavedAction }

const KEY = 'cellar.actions', DAMAGED = 'cellar.actions.unreadable', ALLOWED = 'cellar.actions.allowed'
/** Browser storage holds about 5 million characters for the whole app. */
const TOTAL = 2_000_000, REMEMBERED = 1000
const get = (key: string): string | null => { try { return globalThis.localStorage?.getItem(key) ?? null } catch { return null } }
function put(key: string, text: string): void {
  try { globalThis.localStorage?.setItem(key, text) } catch { throw new Error('The action could not be kept: the storage of the app is full.') }
}

function read(): SavedAction[] {
  const text = get(KEY)
  if (!text) return []
  const parsed = (): { version?: unknown; actions?: unknown } | null => { try { return JSON.parse(text) } catch { return null } }
  const v = parsed()
  const { actions, bad } = parseActions(v?.version === 1 ? v.actions : null)
  // Whatever cannot be read stays on the computer, out of the way of what is saved next.
  if (v?.version !== 1 || bad.length) try { put(DAMAGED, text) } catch { /* no room: it stays where it is until the next save */ }
  return sorted(actions)
}
const sorted = (l: SavedAction[]): SavedAction[] => [...l].sort((a, b) => a.name.localeCompare(b.name))
export const useLibrary = create<{ actions: SavedAction[] }>(() => ({ actions: read() }))
// Another window saved an action.
globalThis.addEventListener?.('storage', (e) => { if ((e as StorageEvent).key === KEY) useLibrary.setState({ actions: read() }) })

function store(actions: SavedAction[]): void {
  const text = JSON.stringify({ version: 1, actions })
  if (actions.length > ACTION_LIMITS.actions || text.length > TOTAL) throw new Error('Too many actions are kept in the app. Delete some, or keep them in the workbook.')
  put(KEY, text)
  useLibrary.setState({ actions: sorted(actions) })
}
const same = (a: string, b: string): boolean => a.trim().toLowerCase() === b.trim().toLowerCase()

export const actionsOf = (wb: Workbook): SavedAction[] => wb.props.actions ?? []
export const listActions = (wb: Workbook = useDoc.getState().workbook): Kept[] =>
  [...actionsOf(wb).map((action) => ({ place: 'workbook' as const, action })), ...useLibrary.getState().actions.map((action) => ({ place: 'app' as const, action }))]
/** By name or id; what the workbook has comes first. */
export const findAction = (name: string, place?: Place): Kept | undefined => {
  const all = listActions().filter((k) => !place || k.place === place)
  return all.find((k) => k.action.id === name) ?? all.find((k) => same(k.action.name, name))
}
/** The action that a click on an object runs. */
export const actionOfMacro = (macro: string): Kept | undefined => listActions().find((k) => runsAction(macro, k.action.id))

/** Keep an action; the one with its id is replaced. Throws when another one has the name. */
export async function keepAction(raw: SavedAction, place: Place): Promise<SavedAction> {
  const action = parseAction(raw)
  if (place === 'workbook') return docCall<SavedAction>(useDoc.getState().workbook, 'cmd', 'saveAction', core.saveAction as never, [action])
  const now = read()
  if (now.some((a) => a.id !== action.id && same(a.name, action.name))) throw new Error(`An action called “${action.name}” is already kept in the app.`)
  store([...now.filter((a) => a.id !== action.id), action])
  return action
}
export async function dropAction({ place, action }: Kept): Promise<void> {
  if (place === 'workbook') await docCall(useDoc.getState().workbook, 'cmd', 'deleteAction', core.deleteAction as never, [action.id])
  else store(read().filter((a) => a.id !== action.id))
}
/** A name nothing in this place has yet. */
export function freeName(name: string, place: Place, except?: string): string {
  const taken = listActions().filter((k) => k.place === place && k.action.id !== except).map((k) => k.action.name)
  const base = name.trim().slice(0, ACTION_LIMITS.name - 5) || 'Action'
  for (let i = 1; ; i++) { const t = i === 1 ? base : `${base} (${i})`; if (!taken.some((x) => same(x, t))) return t }
}

const allowed = (): string[] => { try { const v = JSON.parse(get(ALLOWED) ?? '[]') as unknown; return Array.isArray(v) ? v.filter((x) => typeof x === 'string') : [] } catch { return [] } }
/** Whether an action may run without asking: it is the user's own, or they allowed exactly these steps before. */
export const isAllowed = async ({ place, action }: Kept): Promise<boolean> => place === 'app' || allowed().includes(await actionHash(action))
export async function allowAction(action: SavedAction): Promise<void> {
  const hash = await actionHash(action), list = allowed().filter((x) => x !== hash)
  try { put(ALLOWED, JSON.stringify([...list, hash].slice(-REMEMBERED))) } catch { /* it is asked again next time */ }
}
