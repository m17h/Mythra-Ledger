/**
 * Workbooks of other formats (.xls, .xlsb, .ods): turned into an .xlsx package first, which then
 * opens like any other in both document modes. Their own format is never written, so saving asks for
 * a name with .xlsx.
 */
import type { Workbook } from '@core/model/workbook'
import type { Converted } from '@core/io/foreign'
import { fileKind } from '@core/io/foreign/detect'
import { createWorker } from '@renderer/workers/isolation'
import { FOREIGN } from '../../../shared/fileTypes'
import type { ForeignReply } from './foreignWorker'

async function convert(bytes: Uint8Array): Promise<Converted | undefined> {
  if (typeof Worker === 'undefined') return (await import('@core/io/foreign')).convertForeign(bytes)
  const worker = createWorker(() => new Worker(new URL('./foreignWorker.ts', import.meta.url), { type: 'module' }))
  try {
    return await new Promise((resolve, reject) => {
      worker.onmessage = (e: MessageEvent<ForeignReply>) => ('error' in e.data ? reject(new Error(e.data.error)) : resolve(e.data.done))
      worker.onerror = (e) => reject(new Error(e.message || 'This workbook could not be read.'))
      worker.postMessage(bytes)
    })
  } finally { worker.terminate() }
}

export interface Opened { bytes: Uint8Array; /** Set for a file of another format. */ lost?: string[] }
/** What to import for a file's bytes. */
export async function readable(bytes: Uint8Array, name: string): Promise<Opened> {
  const kind = fileKind(bytes)
  // Web pages and lists of values are often given these names.
  if (kind === 'unknown' && FOREIGN.test(name)) throw new Error(`“${name}” is not a workbook, although its name says so. It may be a web page or a text file: open it in the program it came from and save it as .xlsx, or, if it is a list of values, rename it to .csv.`)
  return await convert(bytes) ?? { bytes }
}

/** Documents read from another format, whatever the file is called. */
const foreign = new WeakSet<Workbook>()
export const markForeign = (wb: Workbook): void => void foreign.add(wb)
export const clearForeign = (wb: Workbook): void => void foreign.delete(wb)
export const isForeign = (wb: Workbook): boolean => foreign.has(wb)

/** "a, b and c" */
export const listed = (items: string[]): string => (items.length < 2 ? items.join('') : `${items.slice(0, -1).join(', ')} and ${items[items.length - 1]}`)
