/**
 * UI command registry. The keyboard, toolbar, context menus and the native app
 * menu all dispatch through `run(id, arg)` so behaviour is identical everywhere.
 */
export interface CommandDef {
  id: string
  label: string
  run: (arg?: unknown) => void | Promise<void>
  /** Return false to disable (greyed in menus / ribbon). */
  enabled?: () => boolean
  /** Display shortcut, e.g. "Mod+B" (rendered via shortcutLabel). */
  shortcut?: string
}

import { blockIfLoading, commandAllowedWhileLoading, isDocumentLoading } from '../files/loadingState'
import { isQuitPending } from '../lifecycle/quitGate'
import { refusal } from '../protection/guard'

const registry = new Map<string, CommandDef>()
const listeners = new Set<(id: string) => void>()

export function register(defs: CommandDef[]): void {
  for (const d of defs) registry.set(d.id, d)
}

export function getCommand(id: string): CommandDef | undefined {
  return registry.get(id)
}

export function allCommands(): CommandDef[] {
  return [...registry.values()]
}

let gate: ((id: string) => boolean) | null = null
/** Commands the active sheet cannot take (a chart sheet has no cells) are off everywhere. */
export function setCommandGate(fn: ((id: string) => boolean) | null): void { gate = fn }

/** In a second window on a workbook some commands run in the first one (windows/windows.ts). */
let passing: ((id: string) => { enabled(): boolean; run(arg?: unknown): void } | null) | null = null
export function setPassing(fn: typeof passing): void { passing = fn }

export function isEnabled(id: string): boolean {
  if (isQuitPending() || (gate && !gate(id))) return false
  const elsewhere = passing?.(id)
  if (elsewhere) return elsewhere.enabled()
  const c = registry.get(id)
  if (!c) return false
  // While a workbook streams in, only commands that cannot change it stay enabled.
  if (isDocumentLoading() && !commandAllowedWhileLoading(id)) return false
  try {
    if (refusal(id)) return false
    return c.enabled ? c.enabled() : true
  } catch {
    return false
  }
}

/** Run a command. Returns false when unknown or disabled. */
export function run(id: string, arg?: unknown): boolean {
  if (isQuitPending()) return false
  const elsewhere = passing?.(id)
  if (elsewhere) { if (elsewhere.enabled()) elsewhere.run(arg); return true }
  const c = registry.get(id)
  if (!c) {
    console.warn(`Unknown command: ${id}`)
    return false
  }
  if (isDocumentLoading() && !commandAllowedWhileLoading(id)) { blockIfLoading(); return false }
  if ((gate && !gate(id)) || (c.enabled && !c.enabled())) return false
  // A shortcut for something protection forbids says so; menus and the ribbon show it greyed.
  const refused = refusal(id)
  if (refused) {
    errorReporter(id, refused)
    return false
  }
  try {
    const r = c.run(arg)
    if (r && typeof (r as Promise<void>).catch === 'function') (r as Promise<void>).catch((err) => reportError(id, err))
  } catch (err) {
    reportError(id, err)
  }
  for (const l of listeners) l(id)
  return true
}

/** Observe executed commands (e.g. to refresh UI). */
export function onCommand(l: (id: string) => void): () => void {
  listeners.add(l)
  return () => listeners.delete(l)
}

let errorReporter: (id: string, message: string) => void = (id, m) => console.error(id, m)
export function setErrorReporter(fn: (id: string, message: string) => void): void {
  errorReporter = fn
}

function reportError(id: string, err: unknown): void {
  const message = err instanceof Error ? err.message : String(err)
  console.error(`Command ${id} failed`, err)
  errorReporter(id, message)
}
