/** Refreshing queries and links for a saved action or Claude: only what the user has allowed is read. */
import type { Workbook } from '@core/model/workbook'
import type { QueryDef } from '@core/query'
import type { CmdOpts } from '@core/commands'
import { accessReady, may } from './access'
import { linkSource, updateLinks, usedLinks } from './links'
import { askAccess, loadedQueries, queriesOf, refreshQueries, useQueries } from './queries'
import { outsideOf } from './queryRun'

export function queryNamed(wb: Workbook, name: string): QueryDef {
  const q = queriesOf(wb).find((x) => x.name.toLowerCase() === name.trim().toLowerCase())
  if (!q) throw new Error(`There is no query called “${name}”.`)
  return q
}
const targets = (wb: Workbook, name: unknown): QueryDef[] => {
  if (typeof name !== 'string') return loadedQueries(wb)
  const q = queryNamed(wb, name)
  if (q.excel?.why) throw new Error(`“${q.name}” was made in Excel and cannot be refreshed here.`)
  return [q]
}
/** What the step reads outside the workbook. */
async function reads(wb: Workbook, args: Record<string, unknown>): Promise<string[]> {
  if (args.action === 'update_links') return (await usedLinks(wb)).flatMap((l) => (l.path ? [linkSource(l.path)] : []))
  return outsideOf(queriesOf(wb), targets(wb, args.name).map((q) => q.id))
}
/** Ask the user for whatever these steps read and may not yet. False when they say no. */
export async function askForSources(wb: Workbook, steps: Record<string, unknown>[], what: string): Promise<boolean> {
  const all = new Set<string>()
  // A query that is not there says so when its step runs.
  for (const s of steps) for (const x of await reads(wb, s).catch(() => [])) all.add(x)
  return askAccess(wb, [...all], what)
}

/** refresh or update_links. Throws when something could not be read. */
export async function sourceStep(wb: Workbook, args: Record<string, unknown>, opts?: CmdOpts): Promise<string> {
  await accessReady(wb)
  const no = (await reads(wb, args)).filter((s) => !may(wb, s))
  if (no.length) throw new Error('The user has not allowed reading this source.')
  if (args.action === 'update_links') {
    const links = await usedLinks(wb), r = await updateLinks(wb, links.map((l) => l.index), false, opts)
    if (r.failed.length) throw new Error(`${r.failed[0].path}: ${r.failed[0].message}`)
    return `Updated ${links.length} ${links.length === 1 ? 'link' : 'links'}.`
  }
  const list = targets(wb, args.name)
  if (!list.length) return 'There is nothing to refresh.'
  const r = await refreshQueries(wb, list.map((q) => q.id), opts)
  if (r.cancelled) throw new Error('It was cancelled.')
  if (r.failed.length) throw new Error(r.failed.map((n) => { const q = queriesOf(wb).find((x) => x.name === n); return `${n}: ${(q && useQueries.getState().errors[q.id]) ?? 'it could not be refreshed'}` }).join('; '))
  return `Refreshed ${list.map((q) => q.name).join(', ')}.`
}
