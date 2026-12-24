/**
 * What a workbook would lose if it were saved right now. Found by building the package without its
 * cells and listening to what the writer had to leave out, so it can never disagree with a save.
 */
import type { Workbook } from '../../model/workbook'
import { exportLeanParts, IMAGE_SRC } from '../save/leanPackage'
import { standIn } from '../save/prepare'
import type { FileFormat } from './save'
import type { PreservedLoss } from './types'

export type SaveLoss = PreservedLoss

export interface FileFacts {
  /** Empty: the file will hold everything the opened one did, and everything done since. */
  losses: SaveLoss[]
  /** The workbook has a VBA project (kept, never run). */
  macros: boolean
}

const MACROS: PreservedLoss = { kind: 'macros', message: 'Macros (VBA code): the .xlsx file type cannot hold them. Save as .xlsm to keep them' }

export async function saveLosses(wb: Workbook, opts: { format?: FileFormat } = {}): Promise<SaveLoss[]> {
  const kept = wb.preserved
  // The common case costs nothing: nothing came along, and nothing made here can be beyond a file.
  if (!kept && !wb.props.slicers?.length && !wb.sheets.some((s) => s.props.pivots?.length) && wb.sheets.every((s) => s.props.images.every((im) => IMAGE_SRC.test(im.src)))) return []
  const losses: SaveLoss[] = []
  if (kept?.macros && opts.format === 'xlsx') losses.push({ ...MACROS })
  for (const l of kept?.lost ?? []) losses.push({ ...l, sheets: l.sheets && [...l.sheets] })
  await exportLeanParts(standIn(wb, new Set(wb.sheets.map((s) => s.id))), () => ({ dynamic: [], ranges: {}, hasDynamic: false }), { format: opts.format, losses })
  return merged(losses)
}

export const fileFacts = async (wb: Workbook, opts: { format?: FileFormat } = {}): Promise<FileFacts> => ({ losses: await saveLosses(wb, opts), macros: !!wb.preserved?.macros })

/** One entry per message, with the sheets of all of them. */
function merged(losses: SaveLoss[]): SaveLoss[] {
  const out = new Map<string, SaveLoss>()
  for (const l of losses) {
    const same = out.get(l.message)
    if (!same) { out.set(l.message, l); continue }
    if (l.count !== undefined || same.count !== undefined) same.count = (same.count ?? 1) + (l.count ?? 1)
    if (l.sheets) same.sheets = [...new Set([...(same.sheets ?? []), ...l.sheets])]
  }
  return [...out.values()]
}

/** One line for the user: what, how many, where. */
export function lossText(l: SaveLoss): string {
  const where = l.sheets?.length ? ` (${l.count && l.count > 1 ? `${l.count}, ` : ''}on ${l.sheets.slice(0, 3).map((s) => `“${s}”`).join(', ')}${l.sheets.length > 3 ? ` and ${l.sheets.length - 3} more` : ''})` : l.count && l.count > 1 ? ` (${l.count})` : ''
  return l.message + where
}
