/**
 * An older version beside the document, where the document lives (docOps.ts): it is read once and
 * then compared with, and taken from, as often as the version history asks.
 */
import { importXlsxFast } from '@core/io/fastImport'
import { importXlsx } from '@core/io/xlsx'
import type { Workbook } from '@core/model/workbook'
import { inInvariant } from '@core/locale/region'
import { compareBooks, restoreCells, restoreSheet, type BookDiff } from '@core/versions'
import type { DocOp, OpContext } from './docOps'

/** Any .xlsx, without its formulas being calculated. */
export const readBook = (bytes: Uint8Array): Promise<Workbook> => importXlsxFast(bytes).catch(() => importXlsx(bytes))

/** One at a time for each document; `key` says which. */
const beside = new WeakMap<Workbook, { key: string; book: Workbook }>()
const version = (wb: Workbook, key: string): Workbook => { const b = beside.get(wb); if (b?.key !== key) throw new Error('This version is no longer open. Choose it again.'); return b.book }

export interface PickedCells { sheet: string; was?: string; cells: { row: number; col: number; from?: { row: number; col: number } }[] }

export const VERSION_QUERIES: Record<string, (c: OpContext, arg: unknown) => unknown> = {
  versionOpen: async ({ wb }, arg) => { const { key, bytes } = arg as { key: string; bytes: Uint8Array }; beside.set(wb, { key, book: await readBook(bytes) }) },
  versionClose: ({ wb }) => { beside.delete(wb) },
  versionCompare: ({ wb }, arg): BookDiff => { const { key, limit, plain } = arg as { key: string; limit?: number; plain?: boolean }, compare = () => compareBooks(version(wb, key), wb, limit); return plain ? inInvariant(compare) : compare() },
  versionSheets: ({ wb }, key): string[] => version(wb, key as string).sheets.map((s) => s.name)
}
export const VERSION_OPS: Record<string, DocOp> = {
  versionSheet: { run: ({ wb }, arg) => { const { key, name } = arg as { key: string; name: string }, r = restoreSheet(wb, version(wb, key), name); return { value: r, activeSheetId: r.sheetId } } },
  versionCells: { run: ({ wb }, arg) => { const { key, picked } = arg as { key: string; picked: PickedCells[] }; return { value: restoreCells(wb, version(wb, key), picked) } } }
}
