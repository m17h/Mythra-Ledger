/**
 * Tells the user when saving would cost them something the opened file has: a notice when such a
 * file opens, and a question before the first save over it. Most files never trigger either.
 */
import { fileFacts, lossText, type FileFacts, type SaveLoss } from '@core/io/preserve'
import type { Workbook } from '@core/model/workbook'
import { hostFor } from '../host/current'
import { useUi } from '../state/ui'
import { useDoc } from '../state/doc'
import { listed } from './foreign'
import { workbookFormat } from '../../../shared/fileTypes'

const NOTHING: FileFacts = { losses: [], macros: false }

/** What the document would lose if saved as `path`'s type now (without one: as the type it has). */
export async function documentFacts(wb: Workbook, path?: string): Promise<FileFacts> {
  const format = path === undefined ? undefined : workbookFormat(path)
  try {
    const host = hostFor(wb)
    return host ? await host.query<FileFacts>('fileFacts', { format }, undefined, host.epoch) : await fileFacts(wb, { format })
  } catch (error) {
    // Never in the way of a save.
    console.warn('Could not check what a save would lose', error)
    return NOTHING
  }
}

export const lossList = (losses: SaveLoss[]): string => losses.map((l) => `•  ${lossText(l)}`).join('\n')

/** Kinds of losses the user has agreed to, per document: only new ones are asked about again. */
const accepted = new WeakMap<Workbook, Set<string>>()
const unknown = (wb: Workbook, losses: SaveLoss[]) => losses.filter((l) => !accepted.get(wb)?.has(l.kind))
function accept(wb: Workbook, losses: SaveLoss[]): void {
  const set = accepted.get(wb) ?? new Set<string>()
  for (const l of losses) set.add(l.kind)
  accepted.set(wb, set)
}

export const samePath = (a: string | null, b: string) => a !== null && a.replace(/\\/g, '/').toLowerCase() === b.replace(/\\/g, '/').toLowerCase()

/**
 * Before writing `wb` to `target`. 'save': go ahead; 'copy': the user wants another place (or, for
 * macros, another type); 'cancel'. `current` is the file the document was opened from or saved to.
 */
export async function confirmSave(wb: Workbook, target: string, current: string | null): Promise<'save' | 'copy' | 'cancel'> {
  const { losses } = await documentFacts(wb, target)
  const news = unknown(wb, losses)
  if (!news.length) return 'save'
  const ask = useUi.getState().showMessage
  const macros = news.filter((l) => l.kind === 'macros')
  // Removing macros is the user's choice of type, so it is asked about wherever the file goes.
  if (macros.length) {
    const others = news.filter((l) => l.kind !== 'macros')
    const answer = await ask('Save without macros?', `This workbook contains macros (VBA code), which the .xlsx file type cannot hold. They will not be in the saved file.${others.length ? `\n\nAlso not kept:\n${lossList(others)}` : ''}`, ['Save as .xlsm…', 'Save Without Macros', 'Cancel'])
    if (answer === 'Save as .xlsm…') return 'copy'
    if (answer !== 'Save Without Macros') return 'cancel'
    accept(wb, news)
    return 'save'
  }
  if (!samePath(current, target)) {
    // The original stays as it is: say what the new file lacks, without stopping.
    showLosses(news, 'The saved file does not have everything the original has.')
    accept(wb, news)
    return 'save'
  }
  const answer = await ask('Some content can’t be kept', `Saving over this file will remove:\n\n${lossList(news)}\n\nSave a copy to keep the original file as it is.`, ['Save a Copy…', 'Save Anyway', 'Cancel'])
  if (answer === 'Save a Copy…') { accept(wb, news); return 'copy' }
  if (answer !== 'Save Anyway') return 'cancel'
  accept(wb, news)
  return 'save'
}

function showLosses(losses: SaveLoss[], text: string): void {
  useUi.getState().set({ notice: { text, details: lossList(losses) } })
}

const MACRO_NOTE = 'This workbook contains macros. They are kept in the file and never run here.'

/** Once a file is open and complete. `lost`: what could not be read from a file of another format. */
export async function noteOpened(wb: Workbook, lost: string[] = []): Promise<void> {
  const facts = await documentFacts(wb)
  if (useDoc.getState().workbook !== wb) return
  if (lost.length) useUi.getState().set({ notice: { text: `Not brought over from this file: ${listed(lost)}.`, details: facts.losses.length ? lossList(facts.losses) : undefined } })
  else if (facts.losses.length) showLosses(facts.losses, 'Some content of this file can’t be kept when you save it.')
  if (facts.macros) {
    useUi.getState().set({ status: MACRO_NOTE })
    setTimeout(() => { if (useUi.getState().status === MACRO_NOTE) useUi.getState().set({ status: null }) }, 10_000)
  }
}

/** Suggested name for "Save a Copy…": next to the original. */
export const copyPath = (path: string): string => path.replace(/(\.[^./\\]+)?$/, (ext) => ` - Copy${ext || '.xlsx'}`)
export const macroPath = (path: string): string => path.replace(/(\.[^./\\]+)?$/, '.xlsm')

// ---- documents without a file ---------------------------------------------------------------------

const templates = new WeakMap<Workbook, string>()
/** Name a new workbook after the template it came from, as Excel does ("Invoice1"). */
export function nameFromTemplate(wb: Workbook, template: string, number = '1'): void { templates.set(wb, `${template}${number}`) }
export const templateName = (wb: Workbook): string | null => templates.get(wb) ?? null
