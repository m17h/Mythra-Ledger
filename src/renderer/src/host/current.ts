/**
 * The window's DocumentHost client, if any. Kept free of worker/UI imports so modules shared with
 * the document worker (statusbar/selectionStats, …) can depend on it.
 */
import type { Workbook } from '@core/model/workbook'
import type { DocClient } from './client'
import { ViewWorkbook } from './viewWorkbook'

let client: DocClient | null = null

/** AutoRecover journal text the host produced for a ChangeSet (null: it needs a snapshot). */
const journalTexts = new WeakMap<object, string | null>()
const journalGens = new WeakMap<object, number>()
export function setJournalText(cs: object, text: string | null, gen = 0): void {
  journalTexts.set(cs, text)
  journalGens.set(cs, gen)
}
/** The host journal generation the text was encoded in (see HostCore.journalGen). */
export function journalGenOf(cs: object): number {
  return journalGens.get(cs) ?? 0
}
/** undefined when the host sent no journal for this change set (journaling off). */
export function journalTextOf(cs: object): string | null | undefined {
  return journalTexts.has(cs) ? journalTexts.get(cs)! : undefined
}

export function setHostClient(c: DocClient | null): void {
  client = c
}

/** The running host client, or null with the flag off. */
export function hostClient(): DocClient | null {
  return client
}

/**
 * The host client when `wb` is its CURRENT view replica (flag on), else null. A replica of a
 * document the host has since replaced (open, new, recovered) is not: the host's epoch moved on,
 * and anything aimed at it must not reach the replacement.
 */
export function hostFor(wb: Workbook | null | undefined): DocClient | null {
  return client && wb instanceof ViewWorkbook && wb === client.view ? client : null
}

/** A replica whose document was replaced: never save, export or edit it (it is partial and stale). */
export function isStaleReplica(wb: Workbook | null | undefined): boolean {
  return wb instanceof ViewWorkbook && hostFor(wb) === null
}
