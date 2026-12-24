/**
 * Claude's tools that the window runs (core/api/windowSchemas.ts): data from outside, saved actions
 * and earlier versions. What a document may read is the user's decision: a tool can only make the
 * question come up, never answer it.
 */
import { describeAction, parseAction, type InputValues, type SavedAction } from '@core/actions'
import { windowRegistry, ACTION_HELP, DATA_SOURCE_HELP } from '@core/api/windowSchemas'
import type { ToolRequest } from '@core/api/protocol'
import * as core from '@core/commands'
import { formatAddress, formatRange, parseSheetRange } from '@core/model/address'
import { isError, toText, type QueryDef, type QuerySource, type Step } from '@core/query'
import { isSource, isStep } from '@core/query/validate'
import type { Workbook } from '@core/model/workbook'
import type { z } from 'zod'
import { allowAction, dropAction, findAction, isAllowed, keepAction, listActions, type Kept, type Place } from '../automate/library'
import { performAction } from '../automate/run'
import { linkPath, linkSource, useLinks, statusKey, usedLinks } from '../data/links'
import { accessReady, may } from '../data/access'
import { askAccess, queriesOf, refreshed, useQueries } from '../data/queries'
import { outsideOf, QuerySession } from '../data/queryRun'
import type { Preview } from '../data/queryServe'
import { queryNamed, sourceStep } from '../data/sourceSteps'
import { docCall, docQuery } from '../host/route'
import { useDoc } from '../state/doc'
import { askRestore, compareWithNow, keepNow, lineRange, loadVersions, summaryText, versionPath } from '../versions/versions'
import { needsApproval } from './approvals'

type Args<K extends keyof typeof windowRegistry> = z.infer<(typeof windowRegistry)[K]['schema']>
type Result = Record<string, unknown>
const book = (): Workbook => useDoc.getState().workbook
const need = <T,>(v: T | undefined, name: string): T => { if (v === undefined || v === '') throw new Error(`${name} is required.`); return v }
/** Options that make a change an undo step of Claude's, which its undo tool can take back. */
const mine = async (name: string) => ({ origin: 'claude' as const, label: await docQuery<string>('claudeLabel', name) })
const cmd = async <T,>(name: string, fn: unknown, args: unknown[], read = false): Promise<T> => docCall<T>(book(), 'cmd', name, fn as never, args, read)

/** `work`, unless the tool call runs out of time before. */
async function within<T>(work: Promise<T>, deadline: number, late: string): Promise<T> {
  let timer!: ReturnType<typeof setTimeout>
  const out = new Promise<never>((_, no) => { timer = setTimeout(() => no(new Error(late)), Math.max(0, deadline - Date.now() - 1500)) })
  return Promise.race([work, out]).finally(() => clearTimeout(timer))
}

// ----- what has to be asked first ------------------------------------------------

/** For the card in the panel: what the user is asked before this call; null when nothing. */
export async function windowApproval(tool: string, raw: Record<string, unknown>): Promise<string | null> {
  if (tool === 'data_source') return raw.action === 'delete' ? `delete the query ${String(raw.name ?? '')}` : raw.action === 'break_links' ? `replace formulas that use ${raw.link ? String(raw.link) : 'other workbooks'} by their values` : null
  if (tool !== 'action') return null
  const kept = typeof raw.name === 'string' ? findAction(raw.name, raw.place as Place | undefined) : undefined
  if (raw.action === 'delete') return kept ? `delete the action “${kept.action.name}”` : null
  if (raw.action === 'save') {
    const def = raw.definition as Partial<SavedAction> | undefined, place = (raw.place as Place | undefined) ?? 'workbook', old = findAction(String(def?.name ?? ''), place)
    return old ? `replace the action “${old.action.name}”` : place === 'app' ? `keep the action “${String(def?.name ?? '')}” in the app, for all workbooks` : null
  }
  if (raw.action === 'run' && kept) {
    // The user knows it, and nothing in it is something they are asked about anyway.
    if (await isAllowed(kept) && !kept.action.steps.some((s) => needsApproval(s.tool, s.args))) return null
    const words = describeAction(kept.action)
    return `run the action “${kept.action.name}”: ${words.slice(0, 12).join('; ')}${words.length > 12 ? `; and ${words.length - 12} more steps` : ''}`
  }
  return null
}

export async function runWindowTool(request: ToolRequest): Promise<Result> {
  const { tool, args, deadline } = request
  if (tool === 'data_source') return dataSource(windowRegistry.data_source.schema.parse(args), deadline)
  if (tool === 'action') return actionTool(windowRegistry.action.schema.parse(args), deadline)
  if (tool === 'version_history') return versionTool(windowRegistry.version_history.schema.parse(args), deadline)
  throw new Error(`Unknown tool: ${tool}`)
}

// ----- actions ---------------------------------------------------------------------

const brief = ({ place, action }: Kept): Result => ({
  name: action.name, place, ...(action.description ? { description: action.description } : {}), ...(action.shortcut ? { shortcut: action.shortcut } : {}),
  ...(action.inputs ? { inputs: action.inputs } : {}), steps: action.steps.length
})
const actionNamed = (a: Args<'action'>): Kept => { const k = findAction(need(a.name, 'name'), a.place); if (!k) throw new Error(`There is no action called “${a.name}”.`); return k }

async function actionTool(a: Args<'action'>, deadline: number): Promise<Result> {
  switch (a.action) {
    case 'help': return ACTION_HELP
    case 'list': return { items: listActions().map(brief) }
    case 'get': { const k = actionNamed(a), { id: _id, ...definition } = k.action; return { place: k.place, definition, inWords: describeAction(k.action) } }
    case 'save': {
      const place = a.place ?? 'workbook', { id: _id, ...def } = need(a.definition, 'definition') as Partial<SavedAction>, old = findAction(String(def.name ?? ''), place)
      const action = parseAction({ ...def, ...(old ? { id: old.action.id } : {}) })
      const kept = place === 'workbook' ? await cmd<SavedAction>('saveAction', core.saveAction, [action, await mine('action')]) : await keepAction(action, place)
      return { message: `${old ? 'Changed' : 'Saved'} “${kept.name}” in ${place === 'app' ? 'the app' : 'the workbook'}. The user runs it from the Automate tab.`, inWords: describeAction(kept), button: `shape data.runs = "${kept.name}" makes an object run it` }
    }
    case 'run': {
      const k = actionNamed(a)
      const known = new Set((k.action.inputs ?? []).map((i) => i.name.toLowerCase())), odd = Object.keys(a.values ?? {}).find((x) => !known.has(x.toLowerCase()))
      if (odd) throw new Error(`“${k.action.name}” has no input called “${odd}”.`)
      const values: InputValues = {}
      for (const i of k.action.inputs ?? []) { const given = Object.entries(a.values ?? {}).find(([n]) => n.toLowerCase() === i.name.toLowerCase()); if (given) values[i.name] = given[1] }
      // Asking for the inputs is what the values are for.
      const missing = (k.action.inputs ?? []).filter((i) => values[i.name] === undefined && i.default === undefined)
      if (missing.length) throw new Error(`Give values for: ${missing.map((i) => `${i.name} (${i.type})`).join(', ')}`)
      const { changed } = await performAction(k.action, values, 'claude', deadline - 1500)
      // The user has said yes to these steps on the card, or knew them.
      if (k.place === 'workbook') await allowAction(k.action)
      return { message: changed ? `Ran “${k.action.name}” (${k.action.steps.length} steps, one undo step).` : `Ran “${k.action.name}”; it changed nothing.` }
    }
    case 'delete': {
      const k = actionNamed(a)
      if (k.place === 'workbook') await cmd('deleteAction', core.deleteAction, [k.action.id, await mine('action')]); else await dropAction(k)
      return { message: `Deleted “${k.action.name}”.` }
    }
  }
}

// ----- earlier versions ------------------------------------------------------------

const LISTED = 50, CELLS = 150
const clip = (s: string | undefined): string | null => (s === undefined ? null : s.length > 200 ? `${s.slice(0, 200)}…` : s)
async function versionTool(a: Args<'version_history'>, deadline: number): Promise<Result> {
  if (!versionPath()) throw new Error('This workbook is not saved as .xlsx or .xlsm yet: it has no versions.')
  if (a.action === 'save') { const v = await keepNow(need(a.name?.trim(), 'name')); return { message: `Kept the workbook as it is now as “${v.name}”.`, id: v.id } }
  const list = await loadVersions()
  if (!list) throw new Error('The versions could not be read.')
  if (a.action === 'list') {
    return {
      versions: list.versions.slice(0, LISTED).map((v) => ({ id: v.id, savedAt: new Date(v.savedAt).toISOString(), kind: v.kind, ...(v.name ? { name: v.name } : {}), ...(v.encrypted ? { encrypted: true } : {}), ...(v.summary ? { changes: summaryText(v.summary) } : {}) })),
      ...(list.versions.length > LISTED ? { older: list.versions.length - LISTED } : {}), ...(list.off || !list.limits.on ? { note: 'The user has turned off keeping new versions.' } : list.problem ? { note: list.problem } : {})
    }
  }
  const v = list.versions.find((x) => x.id === need(a.id, 'id'))
  if (!v) throw new Error('There is no version with this id. Call list.')
  const late = 'The user has not answered yet. The question is open in the window.'
  if (a.action === 'restore') {
    const done = await within(askRestore(v, { claude: true, ...(a.sheet === undefined ? {} : { sheet: a.sheet }) }), deadline, late)
    return { restored: done, message: !done ? 'The user did not restore it. Nothing was changed.' : a.sheet === undefined ? 'Restored. What the workbook showed before is a version now, and the file changes when the user saves. Read cells again before you use them.' : `Restored the sheet “${a.sheet}”.` }
  }
  const r = await within(compareWithNow(v, CELLS, true), deadline, late)
  if (!r) throw new Error('This version is encrypted, and the user did not give its password.')
  const sheets = r.diff.sheets.filter((s) => a.sheet === undefined || s.name.toLowerCase() === a.sheet.toLowerCase())
  return {
    cells: r.diff.cells, ...(r.diff.formats ? { formatsOnly: r.diff.formats } : {}), ...(r.diff.names.length ? { definedNames: r.diff.names.slice(0, 50) } : {}), ...(r.diff.other.length ? { workbook: r.diff.other } : {}), sheetsThen: r.sheets.slice(0, 100),
    sheets: sheets.slice(0, 50).map((s) => ({ name: s.name, ...(s.was ? { nameThen: s.was } : {}), change: s.change === 'added' ? 'not in the version' : s.change === 'removed' ? 'only in the version' : 'changed', cells: s.cells, ...(s.lines.length ? { lines: s.lines.slice(0, 50).map((l) => `${l.change} ${l.axis === 'row' ? 'row' : 'column'} ${lineRange(l)}${l.text ? `: ${l.text}` : ''}`) } : {}), ...(s.other.length ? { other: s.other } : {}), ...(s.changes.length ? { changes: s.changes.map((c) => ({ cell: formatAddress(c), ...(c.from ? { cellThen: formatAddress(c.from) } : {}), then: clip(c.was), now: clip(c.now) })) } : {}) })),
    ...(r.diff.more ? { cellsNotListed: r.diff.more } : {})
  }
}

// ----- data from outside -------------------------------------------------------------

/** Names of queries instead of the ids the workbook uses, both ways. */
function sourceIn(wb: Workbook, raw: Record<string, unknown>): QuerySource {
  const s: Record<string, unknown> = raw.kind === 'query' ? { kind: 'query', id: queryNamed(wb, String(raw.query ?? '')).id } : { ...raw }
  if ((s.kind === 'file' || s.kind === 'web' || s.kind === 'folder') && s.content === undefined) s.content = { as: 'csv' }
  if (s.kind === 'web') { const u = URL.canParse(String(s.url)) ? new URL(String(s.url)) : null; if (!u || !/^https?:$/.test(u.protocol)) throw new Error('url must begin with http:// or https://.'); if (u.username || u.password) throw new Error('An address with a user name or password in it is not used: it would be saved in the workbook.') }
  if (!isSource(s)) throw new Error('source is not valid. Call help for the format.')
  return s
}
function stepsIn(wb: Workbook, raw: Record<string, unknown>[]): Step[] {
  return raw.map((x, i) => {
    let s: Record<string, unknown> = x
    if (x.op === 'append' && Array.isArray(x.queries)) s = { ...x, queries: x.queries.map((n) => queryNamed(wb, String(n)).id) }
    if (x.op === 'join') s = { ...x, query: queryNamed(wb, String(x.query ?? '')).id }
    if (!isStep(s)) throw new Error(`Step ${i + 1} (${String(x.op)}) is not valid. Call help for the format.`)
    return s
  })
}
const nameOf = (wb: Workbook, id: string): string => queriesOf(wb).find((q) => q.id === id)?.name ?? '(gone)'
const sourceOut = (wb: Workbook, s: QuerySource): unknown => (s.kind === 'query' ? { kind: 'query', query: nameOf(wb, s.id) } : s)
const stepOut = (wb: Workbook, s: Step): unknown => (s.op === 'append' ? { ...s, queries: s.queries.map((id) => nameOf(wb, id)) } : s.op === 'join' ? { ...s, query: nameOf(wb, s.query) } : s)

function describeQuery(wb: Workbook, q: QueryDef): Result {
  const hit = core.queryTable(wb, q), error = useQueries.getState().errors[q.id]
  return {
    name: q.name, ...(q.description ? { description: q.description } : {}), ...(q.excel?.why ? { madeInExcel: `Read-only here: ${q.excel.why}` } : { source: sourceOut(wb, q.source), steps: q.steps.map((s) => stepOut(wb, s)) }),
    loadedTo: hit ? { table: hit.table.name, sheet: hit.sheet.name, range: formatRange(hit.table.range) } : 'connection only',
    ...(q.refreshOnOpen ? { refreshOnOpen: true } : {}), ...(q.every ? { everyMinutes: q.every } : {}), ...(q.last ? { lastRun: { at: new Date(q.last.at).toISOString(), rows: q.last.rows, rowsWithErrors: q.last.errors } } : {}),
    allowed: outsideOf(queriesOf(wb), [q.id]).every((s) => may(wb, s)), ...(error ? { error } : {})
  }
}
const NOT_YET = 'The user has not answered yet whether this may be read. The question is open in the window: ask them to answer it, then try again.'
async function consent(wb: Workbook, sources: string[], what: string, deadline: number): Promise<void> {
  if (!await within(askAccess(wb, sources, what), deadline, NOT_YET)) throw new Error('The user did not allow reading this source. Nothing was changed.')
  if (book() !== wb) throw new Error('Another workbook was opened.')
}

const SHOWN = 20
const cellText = (v: Preview['rows'][number][number]): unknown => (isError(v) ? toText(v) : typeof v === 'string' && v.length > 300 ? `${v.slice(0, 300)}…` : v)
const table = (p: Preview): Result => ({ columns: p.columns.map((c) => ({ name: c.name, type: c.type })), rows: p.rows.slice(0, SHOWN).map((r) => r.map(cellText)), totalRows: p.total, ...(p.errors ? { rowsWithErrors: p.errors } : {}) })

/** Where to load: "new", or a cell. */
function targetOf(wb: Workbook, text: string): core.LoadTarget {
  if (text.toLowerCase() === 'new') return {}
  const p = parseSheetRange(text), sheet = p && (p.sheet ? wb.getSheetByName(p.sheet) : wb.getSheet(useDoc.getState().activeSheetId))
  if (!p || !sheet) throw new Error(`loadTo: “${text}” is not a cell. Use "new" or a reference such as Sheet2!A1.`)
  return { sheetId: sheet.id, row: p.range.start.row, col: p.range.start.col }
}

async function dataSource(a: Args<'data_source'>, deadline: number): Promise<Result> {
  const wb = book()
  await accessReady(wb)
  switch (a.action) {
    case 'help': return DATA_SOURCE_HELP
    case 'list': {
      const links = wb.links.length ? await cmd<core.LinkInfo[]>('linkList', core.linkList, [], true) : []
      return {
        queries: queriesOf(wb).map((q) => describeQuery(wb, q)),
        links: links.map((l) => { const path = l.other ? null : linkPath(wb, wb.links[l.index]); return { path: l.path, ...(l.other ? { kind: l.other } : { allowed: !!path && may(wb, linkSource(path)), status: path ? useLinks.getState().status[statusKey(path)] : undefined }), used: l.used, ...(l.missing.length ? { missingSheets: l.missing } : {}) } })
      }
    }
    case 'refresh': case 'update_links': {
      const step = { action: a.action, ...(a.name === undefined ? {} : { name: a.name }) }
      const sources = a.action === 'refresh'
        ? outsideOf(queriesOf(wb), (a.name === undefined ? queriesOf(wb) : [queryNamed(wb, a.name)]).map((q) => q.id))
        : (await usedLinks(wb)).flatMap((l) => (l.path ? [linkSource(l.path)] : []))
      await consent(wb, sources, a.action === 'refresh' ? 'Refreshing' : 'Updating the links of this workbook', deadline)
      return { message: await within(sourceStep(wb, step, await mine(a.action)), deadline, 'This is taking long and goes on in the background. Check with list.') }
    }
    case 'delete': { const q = queryNamed(wb, need(a.name, 'name')); await cmd('deleteQuery', core.deleteQuery, [q.id, await mine('delete query')]); return { message: `Deleted the query “${q.name}”. A table it filled stays as an ordinary table.` } }
    case 'break_links': {
      const all = await cmd<core.LinkInfo[]>('linkList', core.linkList, [], true), hit = a.link === undefined ? all.filter((l) => !l.other) : all.filter((l) => l.path === a.link)
      if (!hit.length) throw new Error(a.link === undefined ? 'This workbook has no links to other workbooks.' : `There is no link to “${a.link}”. Use a path from list.`)
      const cells = await cmd<number>('breakLinks', core.breakLinks, [hit.map((l) => l.index), await mine('break links')])
      return { message: `Broke ${hit.length} link(s). ${cells} formula(s) became values.` }
    }
    case 'create': case 'update': case 'preview': return definition(wb, a, deadline)
  }
}

/** A query that is made, changed or tried out. */
async function definition(wb: Workbook, a: Args<'data_source'>, deadline: number): Promise<Result> {
  const old = a.action === 'update' || (a.action === 'preview' && a.source === undefined) ? queryNamed(wb, need(a.name, 'name')) : undefined
  if (old?.excel?.why) throw new Error(`“${old.name}” was made in Excel and is read-only here.`)
  const plain = a.source !== undefined && a.source.kind !== 'query' && a.source.kind !== 'sqlite' && a.source.kind !== 'workbook' && a.source.content === undefined
  let source = a.source ? sourceIn(wb, a.source) : old!.source, steps = a.steps ? stepsIn(wb, a.steps) : a.source ? [] : old!.steps
  const id = old?.id ?? 'tool query', make = (): QueryDef => ({ ...(old ?? { load: {} }), id, name: old?.name ?? 'New query', source, steps })
  const queries = () => (old ? queriesOf(wb).map((q) => (q.id === id ? make() : q)) : [...queriesOf(wb), make()])
  const changed = a.action !== 'update' || a.source !== undefined || a.steps !== undefined, session = new QuerySession(wb)
  const opts = await mine(a.action === 'create' ? 'new query' : 'edit query')
  const settings = async (qid: string): Promise<void> => {
    if (a.newName === undefined && a.refreshOnOpen === undefined && a.everyMinutes === undefined) return
    const q = queriesOf(book()).find((x) => x.id === qid)!
    await cmd('setQueryProperties', core.setQueryProperties, [qid, { name: a.newName ?? q.name, description: q.description, refreshOnOpen: a.refreshOnOpen ?? q.refreshOnOpen, every: a.everyMinutes ?? q.every }, opts])
  }
  try {
    if (!changed) { await settings(id); return { message: `Changed “${a.newName ?? old!.name}”.` } }
    await consent(wb, outsideOf(queries(), [id]), a.action === 'preview' ? 'This preview' : `The query “${a.name ?? 'New query'}”`, deadline)
    const late = 'Reading the source takes too long. Try a smaller one, or let the user do it with Data > Get Data.'
    let choices: string[] | undefined
    if (source.kind !== 'query' && a.source) {
      const outside = source
      let headers = false
      if (plain) {
        // What the file is and holds, as the window finds it out.
        const list = await within(session.choices(outside), deadline, late)
        if (!list.length) throw new Error('There is nothing in this source that could be made a table.')
        source = { ...outside, content: list[0].content } as QuerySource
        headers = !!list[0].headers
        if (list.length > 1) choices = list.slice(0, 50).map((c) => `${c.label} (${c.detail}): ${JSON.stringify(c.content)}`)
      }
      const first = await within(session.first(source as typeof outside, headers), deadline, late)
      source = first.source
      // Headers and types come by themselves when no steps were given.
      if (!a.steps) steps = first.steps
    }
    const loads = a.action === 'create' ? a.loadTo !== undefined : a.action === 'update' && !!core.queryTable(wb, old!)
    const target = a.action === 'create' && a.loadTo !== undefined ? targetOf(wb, a.loadTo) : undefined
    const r = await within(session.run(queries(), id, loads ? {} : { limit: SHOWN }), deadline, late)
    const seen = { ...table(r), steps: steps.map((s) => stepOut(wb, s)), ...(choices ? { otherContents: choices } : {}) }
    if (a.action === 'preview') return seen
    if (book() !== wb) throw new Error('Another workbook was opened.')
    const { last: _l, excel: _e, id: _i, ...rest } = make(), def = { ...rest, ...(old ? { id: old.id } : {}), name: a.action === 'create' ? core.uniqueQueryName(wb, a.name ?? 'Query') : a.newName ?? old!.name }
    if (!loads) {
      const qid = await cmd<string>('saveQuery', core.saveQuery, [def, opts])
      await settings(qid)
      return { message: `${old ? 'Changed' : 'Made'} the query “${def.name}” (connection only).`, ...seen }
    }
    const at = await cmd<core.Loaded & { id: string }>('saveAndLoad', core.saveAndLoad, [def, { columns: r.columns, rows: r.rows }, target, opts])
    refreshed(wb, at.id)
    await settings(at.id)
    const s = book().getSheet(at.sheetId)
    return { message: `“${def.name}”: ${core.loadedText(at)}.`, sheet: s?.name, range: formatRange(at.range), ...seen }
  } finally { session.close() }
}
