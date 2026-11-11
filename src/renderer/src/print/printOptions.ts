/** File › Print settings that persist between visits (like Excel), independent of React state. */
import type { PrintJobOptions } from './printRender'

export type PrintPageOptions = PrintJobOptions & { copies: number }

let remembered: PrintPageOptions = { what: 'active', copies: 1 }

export function rememberedPrintOptions(): PrintPageOptions {
  return { ...remembered }
}

/**
 * Next options after `patch`: always a NEW object (React only re-renders on a new reference),
 * also remembered for the next visit.
 */
export function nextPrintOptions(prev: PrintPageOptions, patch: Partial<PrintPageOptions>): PrintPageOptions {
  const next = { ...prev, ...patch }
  remembered = { ...next }
  return next
}
