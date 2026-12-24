/**
 * Slicers and timelines: inserting them, choosing items, their settings and connections, and keeping
 * them right while PivotTables, tables and sheets change. What is chosen is the filter of the
 * PivotTables or the table (slicers/state.ts), so choosing here changes that filter.
 */
import { newId, commitHooks, type Workbook } from '../model/workbook'
import type { Sheet } from '../model/sheet'
import type { ColumnFilter, SheetProps } from '../model/types'
import { findTable, tableAutoFilter } from '../model/tables'
import { permits, PROTECTED_CELL, protectionOf } from '../model/protection'
import { areaOf, fieldFilter, fieldLabels, sameFilter, withFieldFilter, type FieldFilter } from '../pivot/fieldFilter'
import { sameName } from '../pivot/fields'
import { PivotError } from '../pivot/items'
import { readPivotSource } from '../pivot/source'
import type { PivotDef } from '../pivot/types'
import { anchorFor, placeAll, sheetAxes } from '../shapes/place'
import type { ShapeDef } from '../shapes/types'
import { columnItems, connectedPivots, dayOf, isDateField, slicedColumn, slicerCache, slicerCaches, slicerData, slicerTitle } from '../slicers/state'
import { remembered } from '../slicers/deleted'
import type { SlicerCache, SlicerView } from '../slicers/types'
import { applyAutoFilter } from './filter'
import type { CmdOpts } from './index'
import { addShape, deleteObjects, updateObjects } from './objects'
import { findPivot, updatePivot, writePivotFilter } from './pivot'

export { sliceableFields, slicerCache, slicerCaches, slicerData, slicerTitle, connectedPivots } from '../slicers/state'

const o = (opts?: CmdOpts) => opts?.origin ?? 'user'
const put = (wb: Workbook, slicers: readonly SlicerCache[]): void => wb.setWorkbookProps({ ...wb.props, slicers: slicers.length ? [...slicers] : undefined })
const clean = <T extends object>(v: T): T => { const c = { ...v } as Record<string, unknown>; for (const k of Object.keys(c)) if (c[k] === undefined) delete c[k]; return c as T }

export const DEFAULT_SLICER = { w: 192, h: 249 }
export const DEFAULT_TIMELINE = { w: 350, h: 144 }

/** "Slicer_Region": a name no slicer and no defined name has. */
export function slicerCacheName(wb: Workbook, kind: SlicerCache['kind'], field: string): string {
  const base = `${kind === 'timeline' ? 'NativeTimeline' : 'Slicer'}_${field.replace(/[^\p{L}\p{N}_.]/gu, '_')}`.slice(0, 240)
  const used = new Set([...slicerCaches(wb).map((c) => c.name.toLowerCase()), ...wb.names.map((n) => n.name.toLowerCase())])
  for (let i = 0; ; i++) { const name = i ? `${base}${i}` : base; if (!used.has(name.toLowerCase())) return name }
}
/** Names of all slicers and timelines, also of those that are only kept; they are unique in the workbook. */
export const viewNames = (wb: Workbook): Set<string> => new Set(wb.sheets.flatMap((s) => (s.props.shapes ?? []).flatMap((x) => (x.slicer ? [(x.slicer.name ?? x.name ?? '').toLowerCase()] : x.other && /^(Slicer|Timeline): /.test(x.other.what) ? [x.other.what.slice(x.other.what.indexOf(':') + 2).toLowerCase()] : []))))
/** "Region 1": a name for a further one. */
export function freeViewName(used: Set<string>, base: string): string {
  for (let i = 0; ; i++) { const name = i ? `${base} ${i}` : base; if (!used.has(name.toLowerCase())) { used.add(name.toLowerCase()); return name } }
}
/** What new slicers filter: a table, or a PivotTable (id). */
export type SlicerTarget = { table: string } | { pivot: string }
export interface InsertSlicersInput {
  target: SlicerTarget
  /** Column names of the table, or fields of the PivotTable. */
  fields: string[]
  timeline?: boolean
  /** Top left corner of the first one, px at zoom 1; the others follow a little lower and further right. */
  at?: { x: number; y: number }
  /** So far from the place beside the data, when there is no `at`. */
  by?: { x: number; y: number }
  /** Ids of the new objects. */
  ids?: string[]
}

/** Insert › Slicer / Timeline. One undo step; returns the ids of the new objects. */
export function insertSlicers(wb: Workbook, sheetId: string, input: InsertSlicersInput, opts?: CmdOpts): string[] {
  const { target, timeline } = input
  if (!input.fields.length) throw new Error('Choose at least one field.')
  if (timeline && 'table' in target) throw new Error('Timelines filter PivotTables. Use a slicer for this table.')
  return wb.transact(opts?.label ?? (timeline ? 'Insert Timeline' : 'Insert Slicer'), () => {
    const free = beside(wb, sheetId, target), at = input.at ?? { x: free.x + (input.by?.x ?? 0), y: free.y + (input.by?.y ?? 0) }, size = timeline ? DEFAULT_TIMELINE : DEFAULT_SLICER, used = viewNames(wb)
    return input.fields.map((field, i) => {
      const cache = 'table' in target ? tableCache(wb, target.table, field) : pivotCache(wb, target.pivot, field, !!timeline)
      const title = slicerTitle(wb, cache), view: SlicerView = { cache: cache.id, ...(timeline ? { level: 'months' as const } : {}) }
      return addShape(wb, sheetId, { ...(input.ids?.[i] ? { id: input.ids[i] } : {}), kind: 'slicer', name: freeViewName(used, title), slicer: view }, anchorFor({ anchor: { from: { row: 0, col: 0 }, to: { row: 0, col: 0 } } }, { x: at.x + 25 * i, y: at.y + 25 * i, ...size }, sheetAxes(wb.getSheet(sheetId)!), 1, 'move'))
    })
  }, o(opts))
}

function beside(wb: Workbook, sheetId: string, target: SlicerTarget): { x: number; y: number } {
  const t = 'table' in target ? findTable(wb, target.table) : undefined, p = 'pivot' in target ? findPivot(wb, target.pivot) : null
  const range = t?.sheet.id === sheetId ? t.table.range : p?.sheetId === sheetId ? p.pivot.output : undefined, axes = sheetAxes(wb.getSheet(sheetId)!)
  return range ? { x: axes.cols.offset(range.end.col + 1) + 20, y: axes.rows.offset(range.start.row) } : { x: 40, y: 40 }
}

function tableCache(wb: Workbook, tableId: string, column: string): SlicerCache {
  const hit = findTable(wb, tableId), i = hit ? hit.table.columns.findIndex((c) => sameName(c.name, column)) : -1
  if (!hit) throw new Error('That table no longer exists.')
  if (i < 0) throw new Error(`Table ${hit.table.name} has no column “${column}”.`)
  if (!hit.table.headerRow) throw new Error('Switch the header row of the table on to use slicers.')
  let id = hit.table.columns[i].id
  const old = id === undefined ? undefined : slicerCaches(wb).find((c) => c.table === hit.table.id && c.column === id)
  if (old) return old
  if (id === undefined) {
    id = newId('column')
    wb.setSheetProp(hit.sheet.id, 'tables', hit.sheet.props.tables.map((t) => (t.id === hit.table.id ? { ...t, columns: t.columns.map((c, k) => (k === i ? { ...c, id } : c)) } : t)))
  }
  const cache: SlicerCache = { id: newId('slicer'), name: slicerCacheName(wb, 'slicer', hit.table.columns[i].name), kind: 'slicer', table: hit.table.id, column: id }
  put(wb, [...slicerCaches(wb), cache])
  return cache
}
function pivotCache(wb: Workbook, pivotId: string, field: string, timeline: boolean): SlicerCache {
  const hit = findPivot(wb, pivotId), kind = timeline ? 'timeline' as const : 'slicer' as const
  if (!hit) throw new PivotError('PivotTable not found.')
  if (hit.pivot.readOnly) throw new PivotError(hit.pivot.readOnly)
  const source = readPivotSource(wb, hit.pivot.source)
  if (timeline && !isDateField(source, field)) throw new PivotError(`“${field}” holds other values than dates. A timeline needs a field with dates only.`)
  fieldLabels(hit.pivot, source, field) // fails for fields that are not there
  const old = slicerCaches(wb).find((c) => c.kind === kind && c.pivots?.includes(hit.pivot.id) && sameName(c.field ?? '', field))
  if (old) return old
  const cache: SlicerCache = { id: newId('slicer'), name: slicerCacheName(wb, kind, field), kind, pivots: [hit.pivot.id], field }
  const seen = remembered(cache, hit.pivot, source)
  if (seen.length) cache.seen = [...seen]
  put(wb, [...slicerCaches(wb), cache])
  return cache
}

const viewOf = (wb: Workbook, sheetId: string, id: string): ShapeDef & { slicer: SlicerView } => {
  const s = wb.getSheet(sheetId)?.props.shapes?.find((x) => x.id === id)
  if (!s?.slicer) throw new Error('That slicer does not exist any more.')
  return s as ShapeDef & { slicer: SlicerView }
}

/** Change how slicers look; undefined takes a setting away. */
export function setSlicerView(wb: Workbook, sheetId: string, ids: readonly string[], patch: Partial<Omit<SlicerView, 'cache'>>, opts?: CmdOpts): void {
  if (patch.columns !== undefined && !(patch.columns >= 1 && patch.columns <= 20000)) throw new Error('A slicer can have 1 to 20,000 columns.')
  if (patch.rowHeight !== undefined && !(patch.rowHeight >= 5 && patch.rowHeight <= 2000)) throw new Error('This button height is not possible.')
  updateObjects(wb, sheetId, ids.map((id) => ({ id, set: { slicer: clean({ ...viewOf(wb, sheetId, id).slicer, ...patch }) } })), { label: 'Format slicer', ...opts })
}

const placeOf = (wb: Workbook, sheetId: string, id: string) => { const sheet = wb.getSheet(sheetId); return sheet && placeAll(sheet.props, sheetAxes(sheet)).find((p) => p.ref.obj.id === id)?.place }
/** Size of an object, px at zoom 1. */
export function objectSize(wb: Workbook, sheetId: string, id: string): { w: number; h: number } | undefined { const p = placeOf(wb, sheetId, id); return p && { w: p.w, h: p.h } }
/** Width of the buttons, px: the slicers become as wide as their columns need. */
export function setButtonWidth(wb: Workbook, sheetId: string, ids: readonly string[], width: number, opts?: CmdOpts): void {
  if (!(width >= 4 && width <= 5000)) throw new Error('This button width is not possible.')
  updateObjects(wb, sheetId, ids.map((id) => { const cols = viewOf(wb, sheetId, id).slicer.columns ?? 1; return { id, place: { w: cols * width + (cols - 1) * 2 + 14 } } }), { label: 'Button width', ...opts })
}

/** The level and position of a timeline: part of using it, also on a protected sheet. */
export function showTimeline(wb: Workbook, sheetId: string, id: string, patch: Pick<SlicerView, 'level' | 'scroll'>, opts?: CmdOpts): void {
  const s = viewOf(wb, sheetId, id), slicer = clean({ ...s.slicer, ...patch })
  if (JSON.stringify(slicer) === JSON.stringify(s.slicer)) return
  usable(wb, sheetId, s)
  wb.transact(opts?.label ?? 'Timeline', () => wb.unguarded(() => wb.setSheetProp(sheetId, 'shapes', wb.getSheet(sheetId)!.props.shapes!.map((x) => (x.id === id ? { ...x, slicer } : x)))), o(opts))
}

export type SlicerSettings = Partial<Pick<SlicerCache, 'name' | 'descending' | 'customLists' | 'noData' | 'showDeleted'>>
/** Slicer Settings: what all views of the cache share, together with those of one view. */
export function setSlicerSettings(wb: Workbook, sheetId: string, id: string, settings: SlicerSettings, view?: Partial<Omit<SlicerView, 'cache'>> & { objectName?: string }, opts?: CmdOpts): void {
  const s = viewOf(wb, sheetId, id), cur = slicerCache(wb, s.slicer.cache)
  if (!cur) throw new Error('This slicer is not connected to anything.')
  const name = settings.name?.trim()
  if (name !== undefined && name !== cur.name) {
    if (!/^[\p{L}_\\][\p{L}\p{N}_.\\]*$/u.test(name)) throw new Error(`“${name}” is not a name that formulas can use.`)
    if (slicerCaches(wb).some((c) => c !== cur && sameName(c.name, name)) || wb.names.some((n) => sameName(n.name, name))) throw new Error(`The name “${name}” is already used.`)
  }
  const { objectName, ...look } = view ?? {}, shown = objectName?.trim()
  if (shown !== undefined && !shown) throw new Error('Type a name.')
  if (shown !== undefined && !sameName(shown, s.slicer.name ?? s.name ?? '') && viewNames(wb).has(shown.toLowerCase())) throw new Error(`Another slicer is named “${shown}”.`)
  wb.transact(opts?.label ?? 'Slicer Settings', () => {
    const next = clean({ ...cur, ...settings, ...(name ? { name } : {}) })
    if (JSON.stringify(next) !== JSON.stringify(cur)) put(wb, slicerCaches(wb).map((c) => (c === cur ? next : c)))
    if (view) updateObjects(wb, sheetId, [{ id, set: { ...(shown ? { name: shown } : {}), slicer: clean({ ...s.slicer, ...look, ...(shown ? { name: undefined } : {}) }) } }])
  }, o(opts))
}

/** PivotTables a slicer can be connected to: those with the same data. `on`: they are. */
export function slicerConnections(wb: Workbook, cacheId: string): { id: string; name: string; sheet: string; on: boolean }[] {
  const c = slicerCache(wb, cacheId), first = c && connectedPivots(wb, c)[0]
  if (!c?.pivots) return []
  const on = new Set(c.pivots)
  return wb.sheets.flatMap((sheet) => (sheet.props.pivots ?? []).filter((p) => !p.readOnly && (on.has(p.id) || (first ? sameData(first.pivot, p) : hasField(wb, p, c)))).map((p) => ({ id: p.id, name: p.name, sheet: sheet.name, on: on.has(p.id) })))
}
const hasField = (wb: Workbook, p: PivotDef, c: SlicerCache): boolean => { try { fieldLabels(p, readPivotSource(wb, p.source), c.field!); return true } catch { return false } }
const shared = (p: PivotDef) => JSON.stringify([p.source.table ?? p.source.name ?? [p.source.sheetId, p.source.range], p.groups ?? [], p.calcFields ?? [], p.calcItems ?? []])
/** In a file they can stand on one cache, which a slicer asks for. */
const sameData = (a: PivotDef, b: PivotDef): boolean => (a.cache !== undefined && a.cache === b.cache) || (a.cache === undefined || b.cache === undefined ? shared(a) === shared(b) : false)

/** Report Connections: the PivotTables one slicer filters. New ones take over its filter. */
export function connectSlicer(wb: Workbook, cacheId: string, pivotIds: readonly string[], opts?: CmdOpts & { force?: boolean }): void {
  const c = slicerCache(wb, cacheId)
  if (!c?.pivots) throw new Error('This slicer filters a table: it has no connections to PivotTables.')
  const known = new Set(slicerConnections(wb, cacheId).map((x) => x.id))
  for (const id of pivotIds) if (!known.has(id)) throw new PivotError('A slicer can only be connected to PivotTables that share its data.')
  wb.transact(opts?.label ?? 'Report Connections', () => {
    const before = connectedPivots(wb, c), wanted = new Set(pivotIds), from = before[0]?.pivot
    const list = () => fieldLabels(from!, readPivotSource(wb, from!.source), c.field!)
    const filter = from && fieldFilter(from, c.field!, list)
    put(wb, slicerCaches(wb).map((x) => (x.id === cacheId ? { ...x, pivots: [...pivotIds] } : x)))
    // One slicer goes with one cache: from now on they refresh, group and change their source together.
    if (pivotIds.length > 1) {
      const cache = pivotIds.map((id) => findPivot(wb, id)!.pivot.cache).find((x) => x !== undefined) ?? newId('cache')
      for (const s of wb.sheets) if (s.props.pivots?.some((p) => wanted.has(p.id) && p.cache === undefined)) wb.setSheetProp(s.id, 'pivots', s.props.pivots.map((p) => (wanted.has(p.id) && p.cache === undefined ? { ...p, cache } : p)))
    }
    if (filter) for (const id of pivotIds) if (!before.some((b) => b.pivot.id === id)) { const at = findPivot(wb, id)!; writePivotFilter(wb, at.sheetId, id, c.field!, filter, opts?.force) }
    for (const b of before) if (!wanted.has(b.pivot.id)) release(wb, b.pivot.id, c, opts?.force)
  }, o(opts))
}

/** Slicers and timelines that filter a PivotTable, and those that could. */
export function pivotSlicers(wb: Workbook, pivotId: string): { id: string; caption: string; kind: SlicerCache['kind']; sheet: string; on: boolean }[] {
  return slicerCaches(wb).filter((c) => c.pivots && slicerConnections(wb, c.id).some((x) => x.id === pivotId)).map((c) => {
    const sheet = wb.sheets.find((s) => s.props.shapes?.some((x) => x.slicer?.cache === c.id)), view = sheet?.props.shapes?.find((x) => x.slicer?.cache === c.id)
    return { id: c.id, caption: view?.slicer?.caption ?? c.field ?? '', kind: c.kind, sheet: sheet?.name ?? '', on: !!c.pivots?.includes(pivotId) }
  })
}
/** Filter Connections: the slicers that filter one PivotTable. */
export function connectPivot(wb: Workbook, pivotId: string, cacheIds: readonly string[], opts?: CmdOpts & { force?: boolean }): void {
  const wanted = new Set(cacheIds)
  wb.transact(opts?.label ?? 'Filter Connections', () => {
    for (const x of pivotSlicers(wb, pivotId)) if (x.on !== wanted.has(x.id)) {
      const now = slicerCache(wb, x.id)!.pivots!
      connectSlicer(wb, x.id, x.on ? now.filter((p) => p !== pivotId) : [...now, pivotId], opts)
    }
  }, o(opts))
}

/** A slicer let go of a PivotTable: a filter on a field that is not in the report goes with it. */
function release(wb: Workbook, pivotId: string, c: SlicerCache, force?: boolean): void {
  const at = findPivot(wb, pivotId), field = c.field!
  if (!at || at.pivot.readOnly || !at.pivot.offReport?.some((f) => sameName(f.field, field))) return
  if (slicerCaches(wb).some((x) => x.id !== c.id && x.kind === c.kind && x.pivots?.includes(pivotId) && sameName(x.field ?? '', field))) return
  const was = at.pivot.offReport.find((f) => sameName(f.field, field))!
  const rest = c.kind === 'timeline' ? { ...was, labelFilter: undefined } : areaOf(at.pivot, field) ? was : { ...was, hidden: undefined }
  const off = [...at.pivot.offReport.filter((f) => f !== was), ...(rest.hidden?.length || rest.labelFilter ? [clean(rest)] : [])]
  updatePivot(wb, at.sheetId, pivotId, { offReport: off.length ? off : undefined }, { force })
}

// ---------------------------------------------------------------------------
// Choosing
// ---------------------------------------------------------------------------

export type SlicerPick =
  /** Only these items; or turn these on and off. */
  | { items: string[]; toggle?: boolean }
  /** Days (serials), both included. */
  | { from: number; to: number }
  | 'clear'

/** Locked objects of a protected sheet do not react, unless objects may be edited there. */
function usable(wb: Workbook, sheetId: string, s: ShapeDef): void {
  const p = wb.guards ? protectionOf(wb.getSheet(sheetId)) : null
  if (p && s.locked !== false && !permits(p, 'allowEditObjects')) throw new Error(PROTECTED_CELL)
}

/** Click on items of a slicer, or a stretch of a timeline. Filters every PivotTable it is connected to, or its table. */
export function pickSlicer(wb: Workbook, sheetId: string, id: string, pick: SlicerPick, opts?: CmdOpts & { force?: boolean }): void {
  const s = viewOf(wb, sheetId, id), c = slicerCache(wb, s.slicer.cache)
  if (!c) throw new Error('This slicer is not connected to anything.')
  usable(wb, sheetId, s)
  const label = opts?.label ?? (pick === 'clear' ? 'Clear Filter' : c.kind === 'timeline' ? 'Timeline' : 'Slicer')
  if (c.table !== undefined) return pickTable(wb, c, pick, label, opts)
  const list = connectedPivots(wb, c)
  if (!list.length) throw new Error(c.kind === 'timeline' ? 'This timeline is not connected to a PivotTable.' : 'This slicer is not connected to a PivotTable.')
  wb.transact(label, () => {
    for (const { sheet, pivot } of list) {
      const now = findPivot(wb, pivot.id)!.pivot, labels = fieldLabels(now, readPivotSource(wb, now.source), c.field!), was = fieldFilter(now, c.field!, () => labels)
      // Without "several filters per field" a new one takes the place of the other kind.
      const both = !!now.options?.multipleFilters, next: FieldFilter = { ...was }
      if (pick === 'clear') { if (c.kind === 'timeline') delete next.label; else { delete next.hidden; if (next.label && !next.label.date) delete next.label } }
      else if ('from' in pick) {
        next.label = { op: 'between', value: Math.min(pick.from, pick.to), value2: Math.max(pick.from, pick.to), date: true }
        if (!both) delete next.hidden
      } else {
        const on = chosen(labels, (l) => !was.hidden?.some((h) => sameName(h, l)), pick)
        if (on) next.hidden = labels.filter((l) => !on.has(l.toLowerCase()))
        else delete next.hidden
        if (next.hidden && !both) delete next.label
      }
      if (next.hidden && next.hidden.length === labels.length) continue // none of its items: another PivotTable has them
      if (!sameFilter(was, next)) writePivotFilter(wb, sheet.id, pivot.id, c.field!, next, opts?.force)
    }
  }, o(opts))
}

/** What is chosen after a click; null = everything. */
function chosen(all: readonly string[], isOn: (label: string) => boolean, pick: { items: string[]; toggle?: boolean }): Set<string> | null {
  const named = new Set(pick.items.map((x) => x.toLowerCase()))
  const on = new Set(all.filter((l) => (pick.toggle ? isOn(l) !== named.has(l.toLowerCase()) : named.has(l.toLowerCase()))).map((l) => l.toLowerCase()))
  return on.size === all.length || (!on.size && pick.toggle) ? null : on
}

function pickTable(wb: Workbook, c: SlicerCache, pick: SlicerPick, label: string, opts?: CmdOpts): void {
  const at = slicedColumn(wb, c)
  if (!at) throw new Error('This slicer is not connected to a table.')
  const { sheet, table, index } = at, col = table.range.start.col + index
  if (!table.headerRow) throw new Error('The table has no header row. Switch it on to filter the table.')
  if (pick !== 'clear' && 'from' in pick) throw new Error('Timelines filter PivotTables.')
  const af = tableAutoFilter(table), { [col]: _own, ...columns } = af.columns
  if (pick !== 'clear') {
    const data = slicerData(wb, [c.id])[c.id], items = columnItems(wb, sheet, table, index), state = new Map(data.items.map((x) => [x.label.toLowerCase(), x.on]))
    const on = chosen(items.map((x) => x.text), (l) => state.get(l.toLowerCase()) ?? true, pick)
    if (on) {
      const mine = items.filter((x) => on.has(x.text.toLowerCase())), days = mine.filter((x) => x.date), filter: ColumnFilter = {}
      const texts = mine.filter((x) => !x.date).map((x) => x.text)
      if (texts.length || !days.length) filter.values = texts
      if (days.length) filter.dateGroups = days.map((x) => dayOf(x.value as number))
      columns[col] = filter
    }
  }
  applyAutoFilter(wb, sheet.id, { ...af, columns }, label, table.id, opts?.origin)
}

// ---------------------------------------------------------------------------
// Upkeep
// ---------------------------------------------------------------------------

/**
 * After every change: slicers whose table, column or (last) PivotTable is gone go too, a cache without views is dropped
 * (and with it a filter only it could show). All inside the undo step that caused it.
 */
commitHooks.push((wb, cs) => {
  const list = slicerCaches(wb)
  if (!list.length || !(cs.sheetProps.size || cs.sheetList || cs.names)) return
  const lost = new Set(list.filter((c) => (c.table !== undefined ? !slicedColumn(wb, c) : !!c.pivots?.length && !connectedPivots(wb, c).length)).map((c) => c.id))
  const used = new Set<string>()
  for (const sheet of wb.sheets) {
    const gone: string[] = []
    for (const s of sheet.props.shapes ?? []) if (s.slicer) { if (lost.has(s.slicer.cache)) gone.push(s.id); else used.add(s.slicer.cache) }
    if (gone.length) deleteObjects(wb, sheet.id, gone)
  }
  const kept = slicerCaches(wb).filter((c) => used.has(c.id))
  if (kept.length === list.length) return
  put(wb, kept)
  for (const c of list) if (!used.has(c.id)) for (const id of c.pivots ?? []) {
    // The report has no room to grow back: then it stays filtered, as the field list shows.
    try { release(wb, id, c) } catch (e) { if (!(e instanceof PivotError)) throw e }
  }
})

/**
 * A sheet was duplicated: slicers of its own PivotTables and tables filter the copies of those, under
 * new names; slicers of other sheets' data are further views. `ids`: PivotTables and tables, old -> new.
 */
export function duplicateSlicers(wb: Workbook, copy: Sheet, ids: ReadonlyMap<string, string>): void {
  const shapes = copy.props.shapes
  if (!shapes?.some((s) => s.slicer)) return
  const made = new Map<string, SlicerCache>(), used = viewNames(wb), add: SlicerCache[] = []
  const next: NonNullable<SheetProps['shapes']> = shapes.map((s) => {
    if (!s.slicer) return s
    const c = slicerCache(wb, s.slicer.cache), { name: _n, ...view } = s.slicer
    if (!c) return s
    const own = c.table !== undefined ? ids.has(c.table) : c.pivots?.some((p) => ids.has(p))
    let cache = made.get(c.id)
    if (own && !cache) {
      const { native: _x, ...rest } = c
      cache = { ...rest, id: newId('slicer'), name: '', ...(c.table !== undefined ? { table: ids.get(c.table)! } : { pivots: c.pivots!.flatMap((p) => ids.get(p) ?? []) }) }
      // One after the other: the names of the first count for the next.
      cache.name = slicerCacheName(asBook(wb, add), c.kind, c.name.replace(/^(Slicer|NativeTimeline)_/, '').replace(/\d+$/, ''))
      made.set(c.id, cache)
      add.push(cache)
    }
    return { ...s, name: freeViewName(used, (s.name ?? slicerTitle(wb, c)).replace(/ \d+$/, '')), slicer: { ...view, cache: cache?.id ?? c.id } }
  })
  if (add.length) put(wb, [...slicerCaches(wb), ...add])
  wb.setSheetProp(copy.id, 'shapes', next)
}
const asBook = (wb: Workbook, add: readonly SlicerCache[]): Workbook => ({ names: wb.names, props: { ...wb.props, slicers: [...slicerCaches(wb), ...add] } }) as unknown as Workbook

/** Slicers being pasted: their caches come back when they went with the cut original. Null: there is nothing left for them to filter. */
export function reviveSlicerCache(wb: Workbook, c: SlicerCache | undefined): boolean {
  if (!c) return false
  if (slicerCache(wb, c.id)) return true
  if (c.table !== undefined ? !slicedColumn(wb, c) : !connectedPivots(wb, c).length) return false
  const taken = slicerCaches(wb).some((x) => sameName(x.name, c.name))
  put(wb, [...slicerCaches(wb), taken ? { ...c, name: slicerCacheName(wb, c.kind, c.name.replace(/^(Slicer|NativeTimeline)_/, '')), native: undefined } : c])
  return true
}
