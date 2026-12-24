/**
 * What the user does, as steps of a saved action. The recorder hears about every change in the
 * notation of the document host ([module, name, ...arguments], see host/tap.ts); this turns each
 * into calls of the tool API, which is what actions are made of. Steps are kept in the invariant form, so that an
 * action recorded in one region runs the same in another. What has no such words is not left
 * out silently: the answer is then the reason, which the recorder shows.
 */
import { ACTION_LIMITS, readsOnly } from '@core/actions'
import { countText } from '@core/format'
import { shownPageSetup } from '@core/api/dataTools'
import type { AdvancedFilterArg, CellStyleInput, ClipboardData, ConsolidateOptions, CreateNamesFrom, CreatePivotInput, GoalSeekRequest, NameInput, PivotEdit, SortListArg, SubtotalOptions, TableOptions } from '@core/commands'
import type { ObjectChange } from '@core/commands/objects'
import type { FindOptions } from '@core/commands/findReplace'
import { colToLetters, formatAddress, formatRange, MAX_COLS, MAX_ROWS, quoteSheetName, rangesIntersect, type CellAddress, type RangeAddress } from '@core/model/address'
import { filterByCell, sortKeyFromCell } from '@core/commands/filterCriteria'
import { inputOptions, paneLines, pivotSlicers, slicerConnections, viewPatch, type SheetViewProps } from '@core/commands'
import type { InsertSlicersInput, SlicerPick, SlicerSettings } from '@core/commands/slicers'
import type { NewCustomView } from '@core/commands/customViews'
import type { NoteLook } from '@core/comments'
import { serialToIso } from '@core/io/pivot/xml'
import { regionTag, invariantSearch, invariantTyped } from '@core/locale/typedText'
import { region as typedIn, US } from '@core/locale/region'
import { pivotAt } from '@core/pivot/getPivotData'
import type { SlicerView } from '@core/slicers/types'
import type { Sheet } from '@core/model/sheet'
import { findTable, showsFilterButtons, tableAt, tableAutoFilter } from '@core/model/tables'
import type { AutoFilter, CellStyle, ChartDef, ColumnFilter, ConditionalFormat, DataValidation, Hyperlink, PrintSettings, SheetProps, TableDef, WorkbookProps } from '@core/model/types'
import type { Workbook } from '@core/model/workbook'
import type { PivotDef } from '@core/pivot/types'
import type { ShapeDef } from '@core/shapes/types'
import type { PasteClipArg } from '../host/docOps'
import type { TappedCall } from '../host/tap'
import type { DocSelection } from '../host/docOps'

type Args = Record<string, unknown>
/** `makes`: this step makes something later steps may need: its id when it is known before. */
export interface Draft { tool: string; args: Args; makes?: { kind: 'sheet' | 'object' | 'table' | 'pivot'; id?: string; name: string } }
/** Steps, the reason why there are none, or null when there is nothing to say (reading, housekeeping). */
export type Translated = Draft[] | string | null

export interface Facts {
  wb: Workbook
  sheetId: string
  selection: DocSelection
  /** The words for a sheet, "" for the one where the action begins, "{Name}" for one it made. */
  sheet(id: string): string
  /** The same for tables, charts, shapes and PivotTables made while recording, by id. */
  made(id: string): string | undefined
  /** Whether the user has selected nothing else since the recording began. */
  untouched: boolean
  /** The first cell of a sheet the window shows, when that is not the first of the sheet. */
  first?(sheetId: string): CellAddress | undefined
  query<T>(name: string, arg?: unknown): T | Promise<T>
}

const line = (axis: 'row' | 'col', i: number): number | string => (axis === 'row' ? i + 1 : colToLetters(i))
const same = (a: RangeAddress, b: RangeAddress): boolean => a.start.row === b.start.row && a.start.col === b.start.col && a.end.row === b.end.row && a.end.col === b.end.col
const cellRange = (c: CellAddress): RangeAddress => ({ start: { row: c.row, col: c.col }, end: { row: c.row, col: c.col } })
const eq = (a: unknown, b: unknown): boolean => JSON.stringify(a) === JSON.stringify(b)
const defined = (o: Args): Args => Object.fromEntries(Object.entries(o).filter(([, v]) => v !== undefined))
/** For tools where null takes a field away. */
const nulls = (o: object): Args => Object.fromEntries(Object.entries(o).map(([k, v]) => [k, v === undefined ? null : v]))
const words = (name: string): string => { const t = name.replace(/([A-Z])/g, ' $1').toLowerCase(); return t[0].toUpperCase() + t.slice(1) }

const PASSWORDS = 'protection (a password never goes into an action)'
/** Never part of an action, and nothing the user did: follow-ups, answers from outside, notes about runs. */
const SILENT = new Set([
  'cmd.autoExpandTables', 'cmd.autoRefreshPivots', 'cmd.onlineAnswers', 'cmd.askAgain', 'cmd.noteRun', 'cmd.placeWorkbook', 'cmd.saveAction', 'cmd.deleteAction', 'cmd.goalSeek', 'cmd.revertGoalSeek',
  'cmd.setBookWindows', 'op.fitNumbers', 'cmd.startSolver', 'cmd.stepSolver', 'cmd.stopSolver', 'cmd.cancelSolver', 'cmd.solverModel', 'cmd.quickLook', 'cmd.endQuickLook', 'op.recalc', 'op.actionNext', 'op.actionCancel'
])
const WHY: Record<string, string> = {
  'cmd.protectSheet': PASSWORDS, 'cmd.unprotectSheet': PASSWORDS, 'cmd.protectWorkbook': PASSWORDS, 'cmd.unprotectWorkbook': PASSWORDS, 'cmd.setEditRanges': PASSWORDS, 'cmd.unlockEditRange': PASSWORDS, 'cmd.setFileSharing': PASSWORDS, 'cmd.setFinal': 'marking as final',
  'cmd.saveQuery': 'editing queries', 'cmd.saveAndLoad': 'getting data (refreshing it can be recorded)', 'cmd.setQueryProperties': 'editing queries', 'cmd.breakLinks': 'breaking links', 'cmd.changeLinkSource': 'changing the source of a link',
  'objects.addImage': 'inserting pictures', 'objects.updateImage': 'changing pictures', 'objects.pasteObjects': 'pasting objects', 'cmd.placeInCell': 'putting pictures into cells', 'cmd.placeObjectsInCells': 'putting pictures into cells', 'cmd.placeOverCells': 'putting pictures above the cells', 'cmd.moveLines': 'moving rows or columns by dragging (cut and insert instead)', 'findReplace.replaceOne': 'replacing one match (Replace All can be recorded)',
  'cmd.addWatches': 'the Watch Window', 'cmd.deleteWatches': 'the Watch Window', 'op.addWatches': 'the Watch Window', 'op.versionSheet': 'restoring from an older version', 'op.versionCells': 'restoring from an older version', 'op.actionStart': 'running another action'
}

/** Words of one change. `call` and the facts are those from before it runs. */
export async function translate(call: TappedCall, f: Facts, label: string): Promise<Translated> {
  const [mod, name, ...args] = call, key = `${mod}.${name}`
  if (SILENT.has(key)) return null
  if (WHY[key]) return WHY[key]
  if (mod === 'tool') return fromTool(f, name, args[0] as Args)
  if (key === 'wb.commit') return label || 'a change'
  const fn = Object.hasOwn(CALLS, key) ? CALLS[key] : undefined
  if (!fn) return (label || words(name)).toLowerCase()
  try {
    return await fn(f, args as never[])
  } catch (e) {
    return `${(label || words(name)).toLowerCase()} (${e instanceof Error ? e.message : String(e)})`
  }
}
/** Whether the recorder knows a call; one it does not know may only have read something. */
export const known = (call: TappedCall): boolean => { const key = `${call[0]}.${call[1]}`; return call[0] === 'tool' || key in CALLS || key in WHY || SILENT.has(key) }

// ----- words for places -----------------------------------------------------

const on = (f: Facts, sheetId: string): Args => { const s = f.sheet(sheetId); return s ? { sheet: s } : {} }
const sheetOf = (f: Facts, id: string): Sheet => { const s = f.wb.getSheet(id); if (!s) throw new Error('the sheet is gone'); return s }
/** A range, "{selection}" while the user works on what was selected when the recording began. */
const at = (f: Facts, sheetId: string, r: RangeAddress): string => (f.untouched && sheetId === f.sheetId && f.selection.ranges.some((x) => same(x, r)) ? '{selection}' : formatRange(r))
/** One cell, "{cell}" for the active one of the selection that is still the first. */
const cell = (f: Facts, sheetId: string, c: CellAddress): string => (f.untouched && sheetId === f.sheetId && f.selection.active.row === c.row && f.selection.active.col === c.col ? '{cell}' : formatAddress({ row: c.row, col: c.col }))
/** A range on whatever sheet, for arguments without a sheet of their own beside them. */
function far(f: Facts, sheetId: string, r: RangeAddress, beside: string): string {
  if (sheetId === beside) return at(f, sheetId, r)
  const s = f.sheet(sheetId)
  if (s.startsWith('{')) return `${s}!${formatRange(r)}`
  return `${quoteSheetName(s || sheetOf(f, sheetId).name)}!${formatRange(r)}`
}
const step = (tool: string, args: Args, makes?: Draft['makes']): Draft => ({ tool, args: defined(args), ...(makes ? { makes } : {}) })
/** The same step for each of several ranges; those of the selection are one "{selection}". */
function each(f: Facts, sheetId: string, ranges: readonly RangeAddress[], make: (range: string) => Draft): Draft[] {
  const seen = new Set<string>(), out: Draft[] = []
  for (const r of ranges) { const t = at(f, sheetId, r); if (!seen.has(t)) { seen.add(t); out.push(make(t)) } }
  return out
}
const letters = (cols: readonly number[]): string[] => cols.map(colToLetters)

// ----- styles ----------------------------------------------------------------

const PARTS = ['font', 'fill', 'border', 'alignment', 'protection', 'numberFormat'] as const
/** A patch with undefined in it, as what is set and what is cleared. */
function stylePatch(patch: CellStyle): Args {
  const style: Args = {}, clear: string[] = []
  for (const [k, v] of Object.entries(patch)) {
    if (!(PARTS as readonly string[]).includes(k)) throw new Error(`${k} cannot be recorded`)
    if (v === undefined) { clear.push(k); continue }
    if (typeof v !== 'object' || k === 'fill') { style[k] = v; continue }
    const kept: Args = {}
    for (const [x, y] of Object.entries(v as Args)) if (y === undefined) clear.push(`${k}.${x}`); else kept[x] = y
    if (Object.keys(kept).length) style[k] = kept
  }
  return { ...(Object.keys(style).length ? { style } : {}), ...(clear.length ? { clear } : {}) }
}

// ----- sheets ----------------------------------------------------------------

/** Lists of a sheet that only grow can be said as what was added. */
function added<T extends { id: string }>(was: readonly T[], now: readonly T[], what: string): T[] {
  if (now.length <= was.length || !was.every((x) => now.some((y) => y === x || eq(x, y)))) throw new Error(`only adding ${what} can be recorded`)
  return now.filter((x) => !was.some((y) => y.id === x.id))
}
function sheetProp(f: Facts, sheetId: string, k: keyof SheetProps, v: unknown): Translated {
  const s = sheetOf(f, sheetId), here = on(f, sheetId)
  if (eq(s.props[k] ?? null, v ?? null)) return null
  switch (k) {
    case 'zoom': return [step('sheet_operation', { ...here, action: 'view', zoom: Math.round((v as number) * 100) })]
    case 'showGridlines': return [step('sheet_operation', { ...here, action: 'view', gridlines: !!v })]
    case 'showHeaders': return [step('sheet_operation', { ...here, action: 'view', headings: !!v })]
    case 'freeze': { const z = v as SheetProps['freeze']; return [step('freeze_panes', { ...here, rows: z?.rows ?? 0, cols: z?.cols ?? 0 })] }
    case 'hidden': return [step('sheet_operation', { ...here, action: v ? 'hide' : 'show' })]
    case 'tabColor': if (!v) return 'removing the color of a sheet tab'; return [step('sheet_operation', { ...here, action: 'tab_color', color: v })]
    case 'conditionalFormats': {
      const now = v as ConditionalFormat[], gone = s.props.conditionalFormats.filter((x) => !now.some((y) => y.id === x.id))
      if (gone.length && now.every((x) => s.props.conditionalFormats.some((y) => y.id === x.id))) {
        const near = f.selection.ranges.filter((r) => gone.some((x) => x.ranges.some((y) => rangesIntersect(y, r))))
        if (gone.every((x) => x.ranges.some((y) => near.some((r) => rangesIntersect(y, r))))) return each(f, sheetId, near, (range) => step('conditional_format', { ...here, action: 'remove', range }))
        if (!now.length) return [step('conditional_format', { ...here, action: 'remove', range: `A1:${colToLetters(MAX_COLS - 1)}${MAX_ROWS}` })]
        return 'deleting one of several rules'
      }
      return added(s.props.conditionalFormats, v as ConditionalFormat[], 'rules').flatMap((c) => each(f, sheetId, c.ranges, (range) => step('conditional_format', { ...here, action: 'add', range, rules: c.rules, stopIfTrue: c.stopIfTrue })))
    }
    case 'dataValidations': {
      const was = s.props.dataValidations, now = v as DataValidation[]
      // Setting it for cells that had some takes them out of the old rule.
      const fresh = now.filter((x) => !was.some((y) => y.id === x.id))
      if (!fresh.length) return now.length < was.length || !now.length ? each(f, sheetId, f.selection.ranges, (range) => step('data_validation', { ...here, action: 'remove', range })) : 'changing data validation'
      return fresh.flatMap(({ id: _id, ranges, showErrorAlert: _a, ...data }) => each(f, sheetId, ranges, (range) => step('data_validation', { ...here, action: 'add', range, data: defined(data) })))
    }
    default: return words(String(k)).toLowerCase()
  }
}
function sheetProps(f: Facts, sheetId: string, patch: Partial<SheetProps>): Translated {
  const out: Draft[] = []
  for (const [k, v] of Object.entries(patch)) { const t = sheetProp(f, sheetId, k as keyof SheetProps, v); if (typeof t === 'string') return t; if (t) out.push(...t) }
  return out
}
function bookProps(f: Facts, now: WorkbookProps): Translated {
  const was = f.wb.props, args: Args = {}
  if (now.calcMode !== was.calcMode) args.mode = now.calcMode === 'autoNoTable' ? 'exceptDataTables' : now.calcMode
  if (!eq(now.iterativeCalc, was.iterativeCalc) && now.iterativeCalc) args.iterative = now.iterativeCalc
  if (!eq(now.actions, was.actions)) return null
  return Object.keys(args).length ? [step('recalculate', { full: false, ...args })] : 'document properties'
}

// ----- tables, filters, sorting -------------------------------------------------

const table = (f: Facts, id: string): { t: TableDef; args: Args } => {
  const hit = findTable(f.wb, id)
  if (!hit) throw new Error('the table is gone')
  return { t: hit.table, args: { ...on(f, hit.sheet.id), table: f.made(id) ?? hit.table.name } }
}
const columnOf = (t: TableDef, c: string | number): string => (typeof c === 'number' ? t.columns[c]?.name ?? '' : c)
const filter = ({ dynamic, ...c }: ColumnFilter): Args => {
  // Compared with what the user sees: "contains 1,5" is something else elsewhere.
  if (typedIn() !== US && c.custom?.some(({ value: v }) => !Number.isFinite(Number(v)) && invariantSearch(v) !== v)) throw new Error('a filter for part of a number or date, which is written differently in other regions')
  return ({ ...defined(c as Args), ...(dynamic ? { dynamic: { type: dynamic.type } } : {}) })
}
function filterStep(f: Facts, sheetId: string, af: AutoFilter | undefined, tableId?: string): Draft[] {
  if (tableId) {
    const { t, args } = table(f, tableId), cols = Object.entries(af?.columns ?? {})
    return [step('table', { ...args, action: 'filter', ...(cols.length ? { columns: Object.fromEntries(cols.map(([c, x]) => [t.columns[Number(c) - t.range.start.col].name, filter(x)])) } : {}) })]
  }
  const was = sheetOf(f, sheetId).props.autoFilter
  if (!af) return [step('set_autofilter', { ...on(f, sheetId), range: formatRange(was?.range ?? f.selection.ranges[0]), enabled: false })]
  const cols = Object.entries(af.columns)
  return [step('set_autofilter', { ...on(f, sheetId), range: at(f, sheetId, af.range), ...(cols.length ? { columns: Object.fromEntries(cols.map(([c, x]) => [colToLetters(Number(c)), filter(x)])) } : {}) })]
}
function sortStep(f: Facts, sheetId: string, a: SortListArg): Draft[] {
  const keys = a.keys.map(({ col, ...k }) => ({ ...(a.leftToRight ? { row: col + 1 } : { column: colToLetters(col) }), ...defined(k as Args) }))
  return [step('sort_range', { ...on(f, sheetId), range: at(f, sheetId, a.range), keys, hasHeader: a.header, ...(a.caseSensitive ? { caseSensitive: true } : {}), ...(a.leftToRight ? { leftToRight: true } : {}) })]
}
const activeTable = (f: Facts): TableDef | null => tableAt(sheetOf(f, f.sheetId), f.selection.active.row, f.selection.active.col) ?? null
/** One question only: a second one would be answered after the change. */
const region = async (f: Facts): Promise<{ region: RangeAddress; header: boolean }> => { const { region, header } = await f.query<{ region: RangeAddress | null; header: boolean }>('duplicatesSetup'); if (!region) throw new Error('there is no data here'); return { region, header } }

// ----- writing ---------------------------------------------------------------------

const CHUNK = 10_000, MOST = 100_000
function writeSteps(f: Facts, sheetId: string, from: CellAddress, rows: readonly (readonly unknown[])[]): Translated {
  const width = rows.reduce((w, r) => Math.max(w, r.length), 0)
  if (!width) return null
  if (width * rows.length > MOST) return `entering ${countText(width * rows.length)} cells at once (an action keeps at most ${countText(MOST)})`
  const typed = invariantRows(f, sheetId, from, rows)
  if (typeof typed === 'string') return typed
  rows = typed.rows
  if (rows.length === 1 && width === 1) return [step('write_range', { ...on(f, sheetId), range: cell(f, sheetId, from), values: [[rows[0][0]]] }), ...typed.formats]
  const out: Draft[] = [], per = Math.max(1, Math.floor(CHUNK / width))
  for (let i = 0; i < rows.length; i += per) {
    const part = rows.slice(i, i + per).map((r) => Array.from({ length: width }, (_, j) => r[j] ?? null))
    out.push(step('write_range', { ...on(f, sheetId), range: formatRange({ start: { row: from.row + i, col: from.col }, end: { row: from.row + i + part.length - 1, col: from.col + width - 1 } }), values: part }))
  }
  return [...out, ...typed.formats]
}
/** Texts typed in the user's region in the US form, and formats that form cannot bring along (the user's own currency). */
function invariantRows(f: Facts, sheetId: string, from: CellAddress, rows: readonly (readonly unknown[])[]): { rows: readonly (readonly unknown[])[]; formats: Draft[] } | string {
  if (typedIn() === US) return { rows, formats: [] }
  const s = sheetOf(f, sheetId), names = inputOptions(f.wb, sheetId), own = new Map<string, RangeAddress[]>()
  const out = rows.map((r, i) => r.map((v, j) => {
    const at = { row: from.row + i, col: from.col + j }
    if (typeof v !== 'string' || (s.props.pivots?.length && pivotAt(f.wb, sheetId, at.row, at.col))) return v
    const { text, format } = invariantTyped(v, names)
    const had = format && f.wb.styles.get(s.cells.styleIdOf(at.row, at.col) ?? s.styleIdAt(at.row, at.col)).numberFormat
    if (format && (!had || had === 'General')) {
      const list = own.get(format) ?? [], above = list.find((x) => x.start.col === at.col && x.end.row === at.row - 1)
      if (above) above.end = at
      else list.push({ start: at, end: { ...at } })
      own.set(format, list)
    }
    return text
  }))
  const formats = [...own].flatMap(([numberFormat, list]) => list.map((r) => step('format_range', { ...on(f, sheetId), range: r.start === r.end || same(r, cellRange(r.start)) ? cell(f, sheetId, r.start) : formatRange(r), style: { numberFormat } })))
  return formats.length > 50 ? 'entering many amounts in different places at once' : { rows: out, formats }
}
function fillStep(f: Facts, sheetId: string, r: RangeAddress, dir: 'down' | 'right'): Draft | null {
  const axis = dir === 'down' ? 'row' : 'col', one = r.start[axis] === r.end[axis], from = r.start[axis] - (one ? 1 : 0)
  if (from < 0) return null
  const source = { start: { ...r.start, [axis]: from }, end: { ...r.end, [axis]: from } }, to = { start: { ...r.start, [axis]: from + 1 }, end: r.end }
  return step('fill', { ...on(f, sheetId), source: formatRange(source), range: formatRange(to) })
}
const lines = (f: Facts, sheetId: string, axis: 'row' | 'col', action: 'insert' | 'delete', first: number, count: number): Draft[] => {
  const out: Draft[] = []
  for (let left = count; left > 0; left -= 10_000) out.push(step('insert_delete', { ...on(f, sheetId), axis, action, at: line(axis, first), count: Math.min(left, 10_000) }))
  return out
}
const resize = (f: Facts, sheetId: string, axis: 'row' | 'col', from: number, to: number, size: number | undefined): Draft[] => [step('resize', { ...on(f, sheetId), axis, from: line(axis, from), ...(to === from ? {} : { to: line(axis, to) }), size })]

// ----- objects ------------------------------------------------------------------------

function object(f: Facts, sheetId: string, id: string): string {
  const made = f.made(id)
  if (made) return made
  const p = sheetOf(f, sheetId).props, o = [...(p.shapes ?? []), ...p.images, ...p.charts].find((x) => x.id === id)
  if (!o?.name) throw new Error('the object has no name; give it one first (Selection Pane)')
  return o.name
}
/** The fields of a shape as the data of the shape tool. */
function shapeData(s: Partial<ShapeDef>, whole: boolean): Args {
  const out: Args = {}, put = (k: string, v: unknown) => { if (v !== undefined || !whole) out[k] = v === undefined ? null : v }
  for (const [k, v] of Object.entries(s) as [keyof ShapeDef, unknown][]) {
    switch (k) {
      case 'name': if (!whole && v) out.name = v; break
      case 'alt': case 'altTitle': case 'link': case 'line': case 'shadow': case 'glow': case 'softEdge': case 'textLink': case 'fill': put(k, v); break
      case 'reflection': { const r = v as ShapeDef['reflection']; put(k, r && defined({ transparency: r.transparency, size: r.size, distance: r.distance })); break }
      case 'hidden': out.hidden = !!v; break
      case 'locked': out.locked = v !== false; break
      case 'noPrint': out.print = !v; break
      case 'rot': out.rotation = v ?? 0; break
      case 'flipH': case 'flipV': out[k] = !!v; break
      case 'geom': if ((v as ShapeDef['geom'])?.adj && Object.keys((v as { adj: object }).adj).length) out.adjust = (v as { adj: object }).adj; break
      case 'text': {
        const t = v as ShapeDef['text']
        if (!t) { if (!whole) out.text = ''; break }
        const { paras, look, anchor, insets, wrap, warp, center: _c, clip: _l, ...rest } = t
        if (Object.keys(rest).some((x) => rest[x as keyof typeof rest] !== undefined)) throw new Error('this text formatting')
        out.text = defined({ paras, ...look, vertical: anchor, insets, wrap: wrap === false ? false : undefined, form: warp?.preset }); break
      }
      case 'macro': throw new Error('assigning an action to an object')
      case 'id': case 'anchor': case 'kind': case 'control': case 'textBox': case 'z': case 'copyOf': break
      default: if (v !== undefined) throw new Error(`the ${words(k).toLowerCase()} of an object`)
    }
  }
  return out
}
function addShape(f: Facts, sheetId: string, shape: Omit<ShapeDef, 'id' | 'anchor'> & { id?: string }, to: unknown): Draft[] {
  if (shape.kind === 'group' || shape.kind === 'other' || (shape.kind !== 'control' && !shape.geom?.preset)) throw new Error('freeforms and groups cannot be recorded')
  const s = sheetOf(f, sheetId), place = whereIs(s, to)
  const data = shapeData(shape, true), line = shape.kind === 'line'
  if (line) delete data.fill
  return [step('shape', {
    ...on(f, sheetId), action: 'add', ...(shape.kind === 'control' ? { control: shape.control!.type } : { preset: shape.textBox ? 'textBox' : shape.geom!.preset }), ...place,
    ...(shape.ends?.start ? { from: { id: object(f, sheetId, shape.ends.start.id), site: shape.ends.start.site } } : {}), ...(shape.ends?.end ? { to: { id: object(f, sheetId, shape.ends.end.id), site: shape.ends.end.site } } : {}),
    data: shape.kind === 'control' ? defined({ text: data.text, name: data.name }) : data
  }, { kind: 'object', id: shape.id, name: shape.kind === 'control' ? 'Control' : 'Shape' })]
}
/** A box or an anchor as cell, pixels inside it, and size. */
function whereIs(s: Sheet, to: unknown): Args {
  const w = (c: number) => (s.hiddenCols.has(c) ? 0 : s.colWidths.get(c) ?? s.props.defaultColWidth), h = (r: number) => (s.hiddenRows.has(r) ? 0 : s.rowHeights.get(r) ?? s.props.defaultRowHeight)
  const from = (px: number, size: (i: number) => number) => { let i = 0; while (px >= size(i) && i < 1_048_575) px -= size(i++); return { i, d: Math.round(px) } }
  const b = to as { x?: number; y?: number; w?: number; h?: number; from?: CellAddress & { dx?: number; dy?: number }; to?: CellAddress & { dx?: number; dy?: number }; ext?: { w: number; h: number } }
  if (b.x !== undefined) {
    const c = from(b.x, w), r = from(b.y!, h)
    return defined({ at: formatAddress({ row: r.i, col: c.i }), dx: c.d || undefined, dy: r.d || undefined, width: b.w === undefined ? undefined : Math.round(b.w), height: b.h === undefined ? undefined : Math.round(b.h) })
  }
  if (!b.from || !b.to) return {}
  const span = (a: number, da: number, z: number, dz: number, size: (i: number) => number) => { let n = dz - da; for (let i = a; i < z; i++) n += size(i); return Math.max(0, Math.round(n)) }
  return defined({
    at: formatAddress({ row: b.from.row, col: b.from.col }), dx: Math.round(b.from.dx ?? 0) || undefined, dy: Math.round(b.from.dy ?? 0) || undefined,
    width: b.ext?.w ?? span(b.from.col, b.from.dx ?? 0, b.to.col, b.to.dx ?? 0, w), height: b.ext?.h ?? span(b.from.row, b.from.dy ?? 0, b.to.row, b.to.dy ?? 0, h)
  })
}
const PLACED = new Set(['x', 'y', 'w', 'h', 'rot', 'flipH', 'flipV'])
function objectChange(f: Facts, sheetId: string, c: ObjectChange): Draft[] {
  const chart = sheetOf(f, sheetId).props.charts.find((x) => x.id === c.id)
  const p = (c.place ?? {}) as Args
  if (Object.keys(p).some((k) => !PLACED.has(k))) throw new Error('this change of an object')
  const box = p.x !== undefined || p.y !== undefined
  if (box && (p.x === undefined || p.y === undefined)) throw new Error('moving in one direction only')
  const set = c.set as Partial<ShapeDef> | undefined
  const ends = set && 'ends' in set ? set.ends : undefined
  if (set && 'ends' in set) { const { ends: _e, ...rest } = set; c = { ...c, set: rest } }
  const data = { ...(c.set ? shapeData(c.set as Partial<ShapeDef>, false) : {}), ...(p.rot !== undefined ? { rotation: p.rot } : {}), ...(p.flipH !== undefined ? { flipH: p.flipH } : {}), ...(p.flipV !== undefined ? { flipV: p.flipV } : {}), ...(c.placement ? { placement: c.placement } : {}) }
  const geom = (c.set as Partial<ShapeDef> | undefined)?.geom?.preset, was = sheetOf(f, sheetId).props.shapes?.find((x) => x.id === c.id)
  const glue = (e: { id: string; site: number } | undefined) => (e ? { id: object(f, sheetId, e.id), site: e.site } : null)
  void chart
  return [step('shape', {
    ...on(f, sheetId), action: 'update', id: object(f, sheetId, c.id), ...(geom && geom !== was?.geom?.preset ? { preset: geom } : {}), ...(box ? whereIs(sheetOf(f, sheetId), p) : defined({ width: p.w, height: p.h })),
    ...(set && 'ends' in set ? { from: glue(ends?.start), to: glue(ends?.end) } : {}), ...(Object.keys(data).length ? { data } : {})
  })]
}
const objects = (action: string, more: Args = {}) => (f: Facts, [sheetId, ids]: [string, string[]]): Translated => [step('shape', { ...on(f, sheetId), action, ids: ids.map((id) => object(f, sheetId, id)), ...more })]

// ----- PivotTables -----------------------------------------------------------------------

function pivotSource(f: Facts, src: PivotDef['source']): string {
  if (src.table !== undefined) return f.made(src.table) ?? findTable(f.wb, src.table)?.table.name ?? ''
  return src.name ?? far(f, src.sheetId, src.range, '')
}
const PIVOT_KEYS = ['rows', 'cols', 'values', 'filters', 'layout', 'subtotals', 'rowGrandTotals', 'colGrandTotals', 'autoRefresh', 'valuesOn', 'valuesAt', 'style', 'styleOptions', 'options'] as const
function pivotSettings(f: Facts, p: Partial<PivotDef>): Args {
  const out: Args = {}
  for (const [k, v] of Object.entries(p)) {
    if (v === undefined) continue
    if (k === 'source') out.source = pivotSource(f, v as PivotDef['source'])
    else if (k === 'name') out.newName = v
    else if (k === 'style') out.style = v || null
    else if ((PIVOT_KEYS as readonly string[]).includes(k)) out[k] = v
    else throw new Error(`the ${words(k).toLowerCase()} of a PivotTable`)
  }
  return out
}
function pivot(f: Facts, id: string): Args {
  const hit = f.wb.sheets.flatMap((s) => s.props.pivots ?? []).find((p) => p.id === id)
  if (!hit) throw new Error('the PivotTable is gone')
  return { name: f.made(id) ?? hit.name }
}
function createPivot(f: Facts, i: CreatePivotInput): Draft[] {
  return [step('pivot_table', {
    action: 'create', source: pivotSource(f, i.source), destination: i.newSheet || !i.sheetId || !i.location ? 'new' : far(f, i.sheetId, cellRange(i.location), ''), name: i.name, ...pivotSettings(f, defined({ rows: i.rows, cols: i.cols, values: i.values, filters: i.filters, layout: i.layout, style: i.style, ...i.more }) as Partial<PivotDef>),
    ...(i.force ? { overwrite: true } : {})
  }, { kind: 'pivot', name: 'PivotTable' })]
}
function editPivot(f: Facts, id: string, edits: PivotEdit[], force: boolean | undefined): Draft[] {
  const args: Args = { ...pivot(f, id), action: 'update' }, rest: PivotEdit[] = []
  for (const e of edits) {
    if (e.op === 'set') { if (rest.length) throw new Error('this change of a PivotTable'); Object.assign(args, pivotSettings(f, e.patch)) } else if (e.op === 'rename') args.newName = e.name
    else if (e.op === 'clear') Object.assign(args, { rows: [], cols: [], values: [], filters: [] })
    else rest.push(e)
  }
  return [step('pivot_table', { ...args, ...(rest.length ? { edits: rest } : {}), ...(force ? { overwrite: true } : {}) })]
}

// ----- the calls ------------------------------------------------------------------------------

/** The page setup of a sheet when the command is done, as what is different. The recorder calls it. */
export function printChange(was: PrintSettings | undefined, now: PrintSettings | undefined): Args | null {
  const a = shownPageSetup(was), b = shownPageSetup(now), data: Args = {}
  for (const k of new Set([...Object.keys(a), ...Object.keys(b)])) if (!eq(a[k], b[k])) data[k] = b[k] === undefined ? null : b[k]
  return Object.keys(data).length ? data : null
}
export const isPrint = (call: TappedCall): boolean => call[0] === 'print'

type Fn = (f: Facts, a: never[]) => Translated | Promise<Translated>
const CALLS: Record<string, Fn> = {}
const def = <A extends unknown[]>(names: string | string[], fn: (f: Facts, a: A) => Translated | Promise<Translated>): void => { for (const n of [names].flat()) CALLS[n] = fn as unknown as Fn }

def<[string, number, number, string]>('cmd.setCellInput', (f, [s, row, col, raw]) => writeSteps(f, s, { row, col }, [[raw]]))
def<[string, CellAddress, unknown[][]]>('cmd.setRangeInputs', (f, [s, from, rows]) => writeSteps(f, s, from, rows))
def<[string, number, number, string, { at: number; font?: object }[] | undefined]>('cmd.setCellRich', (f, [s, row, col, raw, runs]) => {
  if (!runs?.length || invariantTyped(raw).text !== raw) return runs?.length ? 'text with several looks that reads as a number or date' : writeSteps(f, s, { row, col }, [[raw]])
  return [step('rich_text', { ...on(f, s), action: 'set', range: cell(f, s, { row, col }), runs: runs.map((r, i) => ({ text: raw.slice(r.at, runs[i + 1]?.at), ...(r.font ? { font: r.font } : {}) })).filter((r) => r.text) })]
})
def<[string, RangeAddress[], CellAddress, string]>('fill.fillSelectionInput', (f, [s, ranges, active, raw]) => {
  const typed = writeSteps(f, s, active, [[raw]])
  return !Array.isArray(typed) ? typed : [...typed, ...each(f, s, ranges, (range) => step('fill', { ...on(f, s), source: cell(f, s, active), range }))]
})
def<[string, RangeAddress, CellStyle]>('cmd.formatRange', (f, [s, r, patch]) => { const p = stylePatch(patch); return Object.keys(p).length ? [step('format_range', { ...on(f, s), range: at(f, s, r), ...p })] : null })
def<[string, RangeAddress, string, object | undefined]>('cmd.setBorders', (f, [s, r, preset, edge]) => [step('set_borders', { ...on(f, s), range: at(f, s, r), preset, edge })])
def<[string, RangeAddress, string | undefined]>('cmd.mergeCells', (f, [s, r, mode]) => [step('merge_cells', { ...on(f, s), range: at(f, s, r), mode: mode ?? 'merge' })])
def<[string, RangeAddress]>('cmd.unmergeCells', (f, [s, r]) => [step('merge_cells', { ...on(f, s), range: at(f, s, r), mode: 'unmerge' })])
def<[string, RangeAddress, string | undefined]>('cmd.clearRange', (f, [s, r, what]) => [step('clear_range', { ...on(f, s), range: at(f, s, r), what: what ?? 'contents' })])
def<[string, RangeAddress[]]>('cmd.deleteContents', (f, [s, ranges]) => each(f, s, ranges, (range) => step('clear_range', { ...on(f, s), range, what: 'contents' })))
def<[string, number, number, number | undefined]>('cmd.setColWidths', (f, [s, a, b, w]) => resize(f, s, 'col', a, b, w))
def<[{ spans: { from: number; to: number }[] }]>('op.autofitRows', (f, [{ spans }]) => spans.map((a) => step('resize', { ...on(f, f.sheetId), axis: 'row', from: line('row', a.from), ...(a.to === a.from ? {} : { to: line('row', a.to) }), autofit: true })))
def<[string, number, number, number | undefined]>('cmd.setRowHeights', (f, [s, a, b, h]) => resize(f, s, 'row', a, b, h))
def<[string, 'row' | 'col', number, number, boolean]>('cmd.setHidden', (f, [s, axis, from, to, hidden]) => [step('hide', { ...on(f, s), axis, from: line(axis, from), ...(to === from ? {} : { to: line(axis, to) }), hidden })])
for (const [n, axis, action] of [['insertRows', 'row', 'insert'], ['deleteRows', 'row', 'delete'], ['insertCols', 'col', 'insert'], ['deleteCols', 'col', 'delete']] as const)
  def<[string, number, number | undefined]>(`cmd.${n}`, (f, [s, first, count]) => lines(f, s, axis, action, first, count ?? 1))
for (const action of ['insert', 'delete'] as const) def<[string, RangeAddress, string]>(`cmd.${action}Cells`, (f, [s, r, shift]) => [step('insert_delete', { ...on(f, s), axis: shift === 'right' || shift === 'left' ? 'col' : 'row', action, range: at(f, s, r) })])
def<[string, RangeAddress, string, CellAddress]>('cmd.moveRange', (f, [from, r, to, topLeft]) => [step('paste_special', { ...on(f, to), source: far(f, from, r, to), range: cell(f, to, topLeft), cut: true })])
def<[string, Partial<SheetProps>]>('cmd.setSheetProps', (f, [s, patch]) => sheetProps(f, s, patch))
def<[string, keyof SheetProps, unknown]>('wb.setSheetProp', (f, [s, k, v]) => sheetProp(f, s, k, v))
def<[string, number]>('wb.moveSheet', (f, [s, to]) => [step('sheet_operation', { ...on(f, s), action: 'move', index: to + 1 })])
def<[string, number, number, Hyperlink | undefined]>('wb.setHyperlink', (f, [s, row, col, link]) => [step('hyperlink', { ...on(f, s), range: cell(f, s, { row, col }), ...(link ? { target: link.target, tooltip: link.tooltip } : {}) })])
def<[WorkbookProps]>('wb.setWorkbookProps', (f, [props]) => bookProps(f, props))

def<[string, RangeAddress[], string]>('cmd.applyCellStyle', (f, [s, ranges, name]) => each(f, s, ranges, (range) => step('cell_style', { ...on(f, s), action: 'apply', range, name })))
def<[CellStyleInput]>('cmd.createCellStyle', (_f, [s]) => [step('cell_style', { action: 'create', name: s.name, style: s.style, parts: s.parts })])
def<[string, Partial<CellStyleInput>]>('cmd.modifyCellStyle', (_f, [name, s]) => [step('cell_style', { action: 'update', name, newName: s.name === name ? undefined : s.name, style: s.style, parts: s.parts })])
def<[string, string | undefined]>('cmd.duplicateCellStyle', (_f, [name, as]) => [step('cell_style', { action: 'duplicate', name, newName: as })])
def<[string]>('cmd.deleteCellStyle', (_f, [name]) => [step('cell_style', { action: 'delete', name })])
def<[{ colors: object; major: string; minor: string }]>('cmd.setTheme', (_f, [t]) => [step('theme', { action: 'set', colors: t.colors, fonts: { major: t.major, minor: t.minor } })])
def<[string, object]>('cmd.setThemeColors', (_f, [, colors]) => [step('theme', { action: 'set', colors })])
def<[string, string, string]>('cmd.setThemeFonts', (_f, [, major, minor]) => [step('theme', { action: 'set', fonts: { major, minor } })])
def<[(number | undefined)[][]]>('op.applyPainter', (f, [styles]) => {
  if (styles.length !== 1 || styles[0].length !== 1) return 'Format Painter with several cells (Paste Special > Formats can be recorded)'
  const { styles: all } = f.wb, style = all.get(styles[0][0]) as CellStyle, had = PARTS.filter((k) => style[k] !== undefined)
  if (Object.keys(style).some((k) => !(PARTS as readonly string[]).includes(k) && style[k as keyof CellStyle] !== undefined)) return 'Format Painter with this format'
  return each(f, f.sheetId, f.selection.ranges.slice(-1), (range) => step('format_range', { ...on(f, f.sheetId), range, clear: [...PARTS], ...(had.length ? { style: Object.fromEntries(had.map((k) => [k, style[k]])) } : {}) }))
})

def<[string, RangeAddress[]]>('cmd.insertCheckboxes', (f, [s, ranges]) => each(f, s, ranges, (range) => step('checkbox', { ...on(f, s), action: 'insert', range })))
def<[string, RangeAddress[]]>('cmd.toggleCheckboxes', (f, [s, ranges]) => {
  const sheet = sheetOf(f, s)
  let unticked = false
  for (const r of ranges) for (let row = r.start.row; row <= Math.min(r.end.row, r.start.row + 999) && !unticked; row++) for (let col = r.start.col; col <= Math.min(r.end.col, r.start.col + 99); col++) if (sheet.getValue(row, col) === false) unticked = true
  return each(f, s, ranges, (range) => step('checkbox', { ...on(f, s), action: 'set', range, checked: unticked }))
})
def<[string, CellAddress, string]>('cmd.setNote', (f, [s, c, text]) => [step('comment', { ...on(f, s), action: 'note', range: cell(f, s, c), text })])
def<[string, CellAddress, NoteLook]>('cmd.setNoteLook', (f, [s, c, { font, fill }]) => {
  const { name, underline, size, bold, italic, color } = font ?? {}
  return [step('comment', { ...on(f, s), action: 'format_note', range: cell(f, s, c), style: defined({ font: name, size, bold, italic, underline: font && 'underline' in font ? !!underline : undefined, color, fill }) })]
})
def<[string, CellAddress, { text: string }]>('cmd.addComment', (f, [s, c, p]) => [step('comment', { ...on(f, s), action: 'add', range: cell(f, s, c), text: p.text })])
def<[string, CellAddress, { text: string }]>('cmd.replyToComment', (f, [s, c, p]) => [step('comment', { ...on(f, s), action: 'reply', range: cell(f, s, c), text: p.text })])
def<[string, CellAddress, string | undefined]>('cmd.deleteComment', (f, [s, c, id]) => (id ? 'deleting a reply' : [step('comment', { ...on(f, s), action: 'delete', range: cell(f, s, c) })]))
def<[string, CellAddress, boolean]>('cmd.resolveComment', (f, [s, c, done]) => [step('comment', { ...on(f, s), action: done ? 'resolve' : 'reopen', range: cell(f, s, c) })])
def<[string, CellAddress[] | undefined, boolean]>('cmd.showNotes', (f, [s, cells, visible]) => { const action = visible ? 'show_note' : 'hide_note'; return cells ? cells.slice(0, 200).map((c) => step('comment', { ...on(f, s), action, range: cell(f, s, c) })) : [step('comment', { ...on(f, s), action })] })
def<[string, CellAddress[] | undefined]>('cmd.convertNotes', (f, [s, cells]) => (cells ? cells.slice(0, 200).map((c) => step('comment', { ...on(f, s), action: 'convert_note', range: cell(f, s, c) })) : 'converting all notes'))

def<[{ range: RangeAddress; headers: boolean; styleName?: string }]>('op.createTable', (f, [a]) => [step('table', { ...on(f, f.sheetId), action: 'add', range: at(f, f.sheetId, a.range), hasHeaders: a.headers, ...(a.styleName ? { data: { styleName: a.styleName } } : {}) }, { kind: 'table', name: 'Table' })])
def<[string, RangeAddress, { headers?: boolean; styleName?: string } | undefined]>('cmd.createTable', (f, [s, r, a]) => [step('table', { ...on(f, s), action: 'add', range: at(f, s, r), hasHeaders: a?.headers ?? true, ...(a?.styleName ? { data: { styleName: a.styleName } } : {}) }, { kind: 'table', name: 'Table' })])
def<[string, TableOptions]>('cmd.setTableOptions', (f, [id, patch]) => [step('table', { ...table(f, id).args, action: 'update', data: patch })])
def<[string, string]>('cmd.renameTable', (f, [id, name]) => [step('table', { ...table(f, id).args, action: 'update', data: { name } })])
def<[string]>('cmd.convertTableToRange', (f, [id]) => [step('table', { ...table(f, id).args, action: 'remove' })])
def<[string, RangeAddress]>('cmd.resizeTable', (f, [id, r]) => [step('table', { ...table(f, id).args, action: 'resize', range: formatRange(r) })])
def<[string, number, number | undefined]>('cmd.insertTableRows', (f, [id, first, count]) => [step('table', { ...table(f, id).args, action: 'insert_rows', at: first + 1, count: count ?? 1 })])
def<[string, number, number]>('cmd.deleteTableRows', (f, [id, from, to]) => [step('table', { ...table(f, id).args, action: 'delete_rows', at: from + 1, count: to - from + 1 })])
def<[string]>('cmd.appendTableRow', (f, [id]) => { const { t, args } = table(f, id); return [step('table', { ...args, action: 'insert_rows', at: t.range.end.row + (t.totalsRow ? 0 : 1) + 1 })] })
def<[string, number, number | undefined, { names?: string[] } | undefined]>('cmd.insertTableColumns', (f, [id, first, count, o]) => {
  const { t, args } = table(f, id), before = t.columns[first - t.range.start.col]?.name
  return Array.from({ length: count ?? 1 }, (_, i) => step('table', { ...args, action: 'insert_columns', before, name: o?.names?.[i] }))
})
def<[string, number, number]>('cmd.deleteTableColumns', (f, [id, from, to]) => { const { t, args } = table(f, id); return t.columns.slice(from - t.range.start.col, to - t.range.start.col + 1).map((c) => step('table', { ...args, action: 'delete_columns', column: c.name })) })
def<[string, string | number, string]>('cmd.renameTableColumn', (f, [id, c, name]) => { const { t, args } = table(f, id); return [step('table', { ...args, action: 'rename_column', column: columnOf(t, c), name })] })
def<[string, string | number, string, string | undefined]>('cmd.setTotalsFunction', (f, [id, c, fn, formula]) => { const { t, args } = table(f, id); return [step('table', { ...args, action: 'set_totals', column: columnOf(t, c), totalsFunction: fn, formula })] })
def<[string, string | number, string]>('cmd.setCalculatedColumn', (f, [id, c, formula]) => { const { t, args } = table(f, id); return [step('table', { ...args, action: 'set_formula', column: columnOf(t, c), formula })] })

def<[string, AutoFilter | undefined, string | undefined, string | undefined]>('filter.applyAutoFilter', (f, [s, af, , id]) => filterStep(f, s, af, id))
def<[]>('op.toggleFilter', async (f) => {
  const t = activeTable(f), s = sheetOf(f, f.sheetId)
  if (t) return t.headerRow ? [step('table', { ...table(f, t.id).args, action: 'update', data: { filterButton: !showsFilterButtons(t) } })] : null
  return s.props.autoFilter ? filterStep(f, f.sheetId, undefined) : filterStep(f, f.sheetId, { range: (await region(f)).region, columns: {} })
})
for (const [n, clear] of [['clearFilter', true], ['reapplyFilter', false]] as const) def<[]>(`op.${n}`, (f) => {
  const s = sheetOf(f, f.sheetId), t = activeTable(f), af = t ? tableAutoFilter(t) : s.props.autoFilter
  if (s.props.advancedFilter && !t) return clear ? [step('advanced_filter', { ...on(f, f.sheetId), action: 'clear' })] : 'reapplying an advanced filter'
  return af ? filterStep(f, f.sheetId, clear ? { ...af, columns: {} } : af, t?.id) : null
})
def<[boolean]>('op.sortBy', async (f, [descending]) => {
  const t = activeTable(f), col = f.selection.active.col
  if (t) return sortStep(f, f.sheetId, { range: tableAutoFilter(t).range, header: t.headerRow, keys: [{ col, descending }] })
  const af = sheetOf(f, f.sheetId).props.autoFilter, { region: r, header: guess } = await region(f), inFilter = af && af.range.start.row <= f.selection.active.row && af.range.end.row >= f.selection.active.row
  const range = inFilter ? af.range : r, header = inFilter ? true : guess
  return sortStep(f, f.sheetId, { range, header, keys: [{ col: Math.max(range.start.col, Math.min(range.end.col, col)), descending }] })
})
def<['value' | 'cell' | 'font' | 'icon']>('op.filterBySelected', async (f, [by]) => {
  const t = activeTable(f), { row, col } = f.selection.active, sheet = sheetOf(f, f.sheetId), own = t?.headerRow ? tableAutoFilter(t) : sheet.props.autoFilter
  const af = own && row >= own.range.start.row && row <= own.range.end.row && col >= own.range.start.col && col <= own.range.end.col ? own : { range: (await region(f)).region, columns: {} }
  const same = filterByCell(f.wb, sheet, row, col, by)
  return same ? filterStep(f, f.sheetId, { ...af, columns: { ...af.columns, [col]: same } }, t?.id) : null
})
def<['cellColor' | 'fontColor' | 'icon']>('op.sortBySelected', async (f, [by]) => {
  const key = sortKeyFromCell(f.wb, sheetOf(f, f.sheetId), f.selection.active.row, f.selection.active.col, by), s = await f.query<{ region: RangeAddress | null; header: boolean }>('listSetup')
  return key && s.region ? sortStep(f, f.sheetId, { range: s.region, header: s.header, keys: [key] }) : null
})
def<[SortListArg]>('op.sortList', (f, [a]) => sortStep(f, f.sheetId, a))
def<[string, SortListArg]>('cmd.sortList', (f, [s, a]) => sortStep(f, s, a))
def<[{ columns?: number[]; header?: boolean } | undefined]>('op.removeDuplicates', async (f, [a]) => {
  const t = activeTable(f), { region: r, header } = await region(f)
  return [step('clean_data', { ...on(f, f.sheetId), action: 'remove_duplicates', range: at(f, f.sheetId, r), columns: a?.columns && letters(a.columns), hasHeader: t ? undefined : a?.header ?? header })]
})
def<[]>('op.textToColumns', (f) => {
  // The signs in the texts are those of the region they are split in, wherever the action runs.
  const region = typedIn() === US ? undefined : regionTag()
  if (region === null) return 'splitting texts with your own regional signs'
  return [step('clean_data', { ...on(f, f.sheetId), action: 'text_to_columns', range: at(f, f.sheetId, f.selection.ranges[f.selection.ranges.length - 1]), region })]
})
def<[string, CellAddress]>('cmd.flashFill', (f, [s, c]) => [step('clean_data', { ...on(f, s), action: 'flash_fill', range: cell(f, s, c) })])
def<[{ range: RangeAddress; options: SubtotalOptions }]>('op.addSubtotals', (f, [{ range, options: o }]) => [step('subtotal', { ...on(f, f.sheetId), range: at(f, f.sheetId, range), groupBy: colToLetters(o.groupBy), columns: letters(o.columns), function: o.fn, replace: o.replace, pageBreaks: o.pageBreaks, summaryBelow: o.summaryBelow })])
def<[RangeAddress]>('op.removeSubtotals', (f, [r]) => [step('subtotal', { ...on(f, f.sheetId), action: 'remove', range: at(f, f.sheetId, r) })])
def<[AdvancedFilterArg]>('op.advancedFilter', (f, [a]) => [step('advanced_filter', {
  ...on(f, f.sheetId), range: at(f, f.sheetId, a.range), criteria: a.criteria && far(f, a.criteria.sheetId ?? f.sheetId, a.criteria.range, f.sheetId), copyTo: a.copyTo && far(f, a.copyTo.sheetId ?? f.sheetId, a.copyTo.range, f.sheetId), ...(a.unique ? { unique: true } : {}), ...(a.copyTo ? { overwrite: true } : {})
})])
const nameStep = (f: Facts, i: NameInput, was: { name: string; scopeSheetId?: string } | undefined): Translated => {
  if (was && was.name !== i.name) return 'renaming a name'
  return [step('defined_name', { action: was ? 'update' : 'add', name: i.name, formula: i.formula, comment: i.comment, ...(i.scopeSheetId ? { ...on(f, i.scopeSheetId), sheetScoped: true } : {}) })]
}
def<[{ input: NameInput; replace?: { name: string; scopeSheetId?: string } }]>('op.defineName', (f, [a]) => nameStep(f, a.input, a.replace))
def<[NameInput, { name: string; scopeSheetId?: string } | undefined]>('cmd.defineName', (f, [i, was]) => nameStep(f, i, was))
def<[{ name: string; scopeSheetId?: string }[]]>('cmd.deleteNames', (f, [list]) => list.map((n) => step('defined_name', { action: 'remove', name: n.name, ...(n.scopeSheetId ? { ...on(f, n.scopeSheetId), sheetScoped: true } : {}) })))
def<[{ range: RangeAddress; from: CreateNamesFrom }]>('op.createNames', (f, [a]) => [step('defined_name', { ...on(f, f.sheetId), action: 'create_from_selection', range: at(f, f.sheetId, a.range), from: Object.entries(a.from).filter(([, v]) => v).map(([k]) => k) })])

const addSheet = (name: string | undefined, index: number | undefined): Draft[] => [step('sheet_operation', { action: 'add', name, ...(index === undefined ? {} : { index: index + 1 }) }, { kind: 'sheet', name: name ?? 'New sheet' })]
def<[{ name?: string; index?: number } | undefined]>('op.addSheet', (_f, [a]) => addSheet(a?.name, a?.index))
def<[string | undefined, number | undefined]>('cmd.addSheet', (_f, [name, index]) => addSheet(name, index))
def<[string]>(['op.duplicateSheet', 'cmd.duplicateSheet'], (f, [s]) => [step('sheet_operation', { ...on(f, s), action: 'duplicate' }, { kind: 'sheet', name: 'Copy' })])
def<[string, string]>('cmd.renameSheet', (f, [s, name]) => [step('sheet_operation', { ...on(f, s), action: 'rename', name })])
def<[string]>('cmd.deleteSheet', (f, [s]) => [step('sheet_operation', { ...on(f, s), action: 'delete' })])

def<['down' | 'right']>('op.fill', (f, [dir]) => f.selection.ranges.flatMap((r) => fillStep(f, f.sheetId, r, dir) ?? []))
def<[string, RangeAddress]>('fill.fillDown', (f, [s, r]) => [fillStep(f, s, r, 'down')].flatMap((x) => x ?? []))
def<[string, RangeAddress]>('fill.fillRight', (f, [s, r]) => [fillStep(f, s, r, 'right')].flatMap((x) => x ?? []))
def<[string, RangeAddress, RangeAddress, { mode?: string; what?: string } | undefined]>('fill.autoFill', (f, [s, source, range, o]) => [step('fill', { ...on(f, s), source: formatRange(source), range: formatRange(range), mode: o?.mode ?? 'auto', what: o?.what })])
def<[PasteClipArg]>('op.pasteClip', (f, [a]) => {
  const d = a.data as ClipboardData
  if (d.rows || d.cols) return 'pasting only the visible cells of a copy'
  if (!f.wb.getSheet(d.sourceSheetId)) return 'pasting from another workbook'
  const what = a.what ?? a.mode ?? 'all'
  return [step('paste_special', { ...on(f, f.sheetId), source: far(f, d.sourceSheetId, d.source, f.sheetId), range: at(f, f.sheetId, a.dest), ...(what === 'all' && a.what === undefined ? {} : { what }), ...(a.operation && a.operation !== 'none' ? { operation: a.operation } : {}), ...(a.skipBlanks ? { skipBlanks: true } : {}), ...(a.transpose ? { transpose: true } : {}), ...(a.link ? { link: true } : {}) })]
})
def<[{ source: RangeAddress; target: RangeAddress }]>('op.copyRange', (f, [a]) => [step('paste_special', { ...on(f, f.sheetId), source: at(f, f.sheetId, a.source), range: formatRange(a.target) })])

def<[string, 'row' | 'col', number, number]>('cmd.groupLines', (f, [s, axis, from, to]) => [step('outline', { ...on(f, s), action: 'group', axis, from: line(axis, from), to: line(axis, to) })])
def<[string, 'row' | 'col', number, number]>('cmd.ungroupLines', (f, [s, axis, from, to]) => [step('outline', { ...on(f, s), action: 'ungroup', axis, from: line(axis, from), to: line(axis, to) })])
def<[string, RangeAddress | undefined]>('cmd.clearOutline', (f, [s, r]) => [step('outline', { ...on(f, s), action: 'clear', range: r && at(f, s, r) })])
def<[string, RangeAddress | undefined]>('cmd.autoOutline', (f, [s, r]) => [step('outline', { ...on(f, s), action: 'auto', range: r && at(f, s, r) })])
def<[string, object]>('cmd.setOutlineSettings', (f, [s, o]) => [step('outline', { ...on(f, s), action: 'settings', ...o })])
def<[string, RangeAddress, boolean]>('cmd.setDetail', (f, [s, r, show]) => [step('outline', { ...on(f, s), action: show ? 'expand' : 'collapse', range: at(f, s, r) })])
def<[string, 'row' | 'col', number]>('cmd.showOutlineLevel', (f, [s, axis, level]) => [step('outline', { ...on(f, s), action: 'level', axis, level })])

def<[string, string, string, RangeAddress]>('sparklines.addSparklines', (f, [s, type, data, r]) => [step('sparkline', { ...on(f, s), action: 'add', range: at(f, s, r), data, type })])
def<[string, RangeAddress]>('sparklines.clearSparklines', (f, [s, r]) => [step('sparkline', { ...on(f, s), action: 'clear', range: at(f, s, r) })])
def<[string, string[], Args]>('sparklines.updateSparklineGroups', (f, [s, ids, { type, ...look }]) => (sheetOf(f, s).props.sparklines ?? []).filter((g) => ids.includes(g.id)).map((g) => step('sparkline', { ...on(f, s), action: 'update', range: formatAddress(g.sparklines[0].location), type, ...(Object.keys(look).length ? { look: nulls(look) } : {}) })))

def<[string, Omit<ChartDef, 'id'> & { id?: string }]>('objects.addChart', (f, [s, { id, z: _z, ...chart }]) => (chart.pivot ? 'inserting a PivotChart' : [step('chart', { ...on(f, s), action: 'add', data: defined(chart as Args) }, { kind: 'object', id, name: 'Chart' })]))
def<[Omit<ChartDef, 'id' | 'anchor'> & { id?: string }]>('charts.addChartSheet', (f, [{ id, z: _z, ...chart }]) => (chart.pivot ? 'inserting a PivotChart' : [step('chart', { ...on(f, f.sheetId), action: 'add', data: defined(chart as Args), newSheet: '' }, { kind: 'object', id, name: 'Chart' })]))
def<[string, string, Partial<ChartDef>]>('objects.updateChart', (f, [s, id, patch]) => [step('chart', { ...on(f, s), action: 'update', id: object(f, s, id), data: nulls(patch) })])
def<[string, Omit<ShapeDef, 'id' | 'anchor'>, unknown]>('objects.addShape', (f, [s, shape, to]) => addShape(f, s, shape, to))
def<[string, ObjectChange[]]>('objects.updateObjects', (f, [s, list]) => list.flatMap((c) => objectChange(f, s, c)))
def<[string, Map<string, unknown>]>('objects.setObjectAnchors', (f, [s, anchors]) => [...anchors].map(([id, a]) => step('shape', { ...on(f, s), action: 'update', id: object(f, s, id), ...whereIs(sheetOf(f, s), a) })))
def<[string, string, Args]>('objects.setControl', (f, [s, id, patch]) => [step('shape', { ...on(f, s), action: 'update', id: object(f, s, id), data: { control: nulls(patch) } })])
def('objects.deleteObjects', objects('delete')); def('objects.groupObjects', objects('group')); def('objects.ungroupObjects', objects('ungroup'))
def<[string, string[], string]>('objects.reorderObjects', (f, [s, ids, order]) => objects('order', { order })(f, [s, ids]))
def<[string, string[], string]>('objects.alignObjects', (f, [s, ids, align]) => objects('align', { align })(f, [s, ids]))

def<[CreatePivotInput]>('cmd.createPivot', (f, [i]) => createPivot(f, i))
def<[string, string, PivotEdit[], { force?: boolean } | undefined]>('cmd.editPivot', (f, [, id, edits, o]) => editPivot(f, id, edits, o?.force))
def<[string, string]>('cmd.refreshPivot', (f, [, id]) => [step('pivot_table', { ...pivot(f, id), action: 'refresh' })])
def<[]>('cmd.refreshAllPivots', () => [step('pivot_table', { action: 'refresh_all' })])
def<[string, string, { keepValues?: boolean } | undefined]>('cmd.deletePivot', (f, [, id, o]) => (o?.keepValues ? 'turning a PivotTable into values' : [step('pivot_table', { ...pivot(f, id), action: 'delete' })]))
def<[string, string, { sheetId?: string; location?: CellAddress; newSheet?: boolean }]>('cmd.movePivot', (f, [, id, to]) => [step('pivot_table', { ...pivot(f, id), action: 'move', destination: to.newSheet || !to.sheetId || !to.location ? 'new' : far(f, to.sheetId, cellRange(to.location), '') })])

def<[string, string, FindOptions]>('findReplace.replaceAll', (f, [text, replacement, o]) => {
  if (o.within === 'workbook') return 'Replace All in the whole workbook (within the sheet can be recorded)'
  const used = sheetOf(f, o.sheetId).usedRange(), ranges = o.ranges ?? (used ? [used] : []), search = [invariantSearch(text), invariantSearch(replacement)]
  if (search.includes(null)) return 'Replace All of signs or parts of numbers as your region writes them'
  ;[text, replacement] = search as string[]
  return each(f, o.sheetId, ranges, (range) => step('replace', { ...on(f, o.sheetId), range, text, replacement, caseSensitive: !!o.matchCase, in: 'both', wholeCell: o.entireCell || undefined }))
})
def<[string, CellAddress, ConsolidateOptions]>('cmd.consolidate', (f, [s, c, o]) => (o.books?.length ? 'consolidating other workbooks' : [step('consolidate', { ...on(f, s), at: cell(f, s, c), sources: o.refs, function: o.fn, topLabels: !!o.topLabels, leftLabels: !!o.leftLabels, links: !!o.link, overwrite: !o.onlyEmpty })]))
def<[string, RangeAddress, string, string]>('cmd.dataTableFromText', (f, [s, r, row, col]) => [step('data_table', { ...on(f, s), range: at(f, s, r), rowInput: row || undefined, columnInput: col || undefined })])
def<[GoalSeekRequest]>('cmd.acceptGoalSeek', (f, [r]) => [step('goal_seek', { ...on(f, r.sheetId), cell: cell(f, r.sheetId, r.setCell), target: r.target, changing: far(f, r.changingSheetId ?? r.sheetId, cellRange(r.changingCell), r.sheetId) })])
def<[string, string]>('cmd.showScenario', (f, [s, name]) => [step('scenario', { ...on(f, s), action: 'show', name })])
def<[string]>('cmd.loadQuery', (f, [id]) => { const q = f.wb.props.queries?.find((x) => x.id === id); return q?.load.tableId ? [step('data_source', { action: 'refresh', name: q.name })] : 'loading a query to a new place' })
def<[]>('cmd.applyLinks', () => [step('data_source', { action: 'update_links' })])

// ----- how sheets are shown ---------------------------------------------------------------------

def<[string, Partial<SheetViewProps>]>('cmd.setSheetView', (f, [s, given]) => {
  const p = sheetOf(f, s).props, patch = viewPatch(given), here = on(f, s), now = { ...p, ...patch }, out: Draft[] = []
  const view = defined({ layout: 'view' in patch && patch.view !== p.view ? patch.view ?? 'normal' : undefined, gridlines: 'showGridlines' in patch && patch.showGridlines !== p.showGridlines ? patch.showGridlines : undefined, headings: 'showHeaders' in patch && patch.showHeaders !== p.showHeaders ? patch.showHeaders : undefined, outlineSymbols: 'hideOutline' in patch && !!patch.hideOutline !== !!p.hideOutline ? !patch.hideOutline : undefined, zoom: patch.zoom !== undefined && patch.zoom !== p.zoom ? Math.max(10, Math.min(400, Math.round(patch.zoom * 100))) : undefined })
  if (Object.keys(view).length) out.push(step('sheet_operation', { ...here, action: 'view', ...view }))
  if (patch.split && !eq(patch.split, p.split)) { const n = paneLines(sheetOf(f, s), patch.split, now, f.first?.(s)); out.push(step('freeze_panes', { ...here, rows: n.rows, cols: n.cols, split: true })) }
  else if (patch.freeze && !eq(patch.freeze, p.freeze)) out.push(step('freeze_panes', { ...here, rows: patch.freeze.rows, cols: patch.freeze.cols }))
  else if (('split' in patch || 'freeze' in patch) && !now.split && !now.freeze && (p.split || p.freeze)) out.push(step('freeze_panes', { ...here, rows: 0, cols: 0 }))
  return out
})
def<[NewCustomView]>('cmd.addCustomView', (_f, [v]) => [step('sheet_operation', { action: 'save_view', name: v.name.trim(), ...(v.print ? {} : { print: false }), ...(v.hidden ? {} : { hidden: false }) })])
const viewName = (f: Facts, id: string): string => { const v = f.wb.props.customViews?.find((x) => x.id === id); if (!v) throw new Error('the view is gone'); return v.name }
def<[string]>('cmd.applyCustomView', (f, [id]) => [step('sheet_operation', { action: 'show_view', name: viewName(f, id) })])
def<[string]>('cmd.deleteCustomView', (f, [id]) => [step('sheet_operation', { action: 'delete_view', name: viewName(f, id) })])

// ----- slicers and timelines ----------------------------------------------------------------------

const slicerStep = (f: Facts, s: string, ids: readonly string[], slicer: Args, data: Args = {}): Draft => step('shape', { ...on(f, s), action: 'update', ...(ids.length === 1 ? { id: object(f, s, ids[0]) } : { ids: ids.map((id) => object(f, s, id)) }), data: { ...data, ...(Object.keys(slicer).length ? { slicer } : {}) } })
/** Settings as the tool names them; absent ones stand for the default. */
function slicerLook(patch: Partial<Omit<SlicerView, 'cache'>>): Args {
  const out: Args = {}
  for (const [k, v] of Object.entries(patch) as [keyof SlicerView, unknown][]) switch (k) {
    case 'caption': case 'style': out[k] = v ?? null; break
    case 'columns': out.columns = v ?? 1; break
    case 'rowHeight': if (v === undefined) throw new Error('taking the height of the buttons back'); out.buttonHeight = v; break
    case 'header': case 'selectionLabel': case 'levelLabel': case 'scrollbar': out[k] = v !== false; break
    case 'fixed': out.fixed = !!v; break
    case 'level': out.level = v; break
    case 'scroll': case 'cache': case 'name': break
    default: throw new Error(`the ${words(k).toLowerCase()} of a slicer`)
  }
  return out
}
def<[string, InsertSlicersInput]>('cmd.insertSlicers', (f, [s, i]) => {
  if (i.at) throw new Error('this way to insert a slicer')
  const target = 'table' in i.target ? { table: table(f, i.target.table).args.table } : { pivot: pivot(f, i.target.pivot).name }
  return i.fields.map((field, n) => step('shape', { ...on(f, s), action: 'add', ...(n ? { dx: 25 * n, dy: 25 * n } : {}), data: { slicer: { ...target, field, ...(i.timeline ? { timeline: true } : {}) } } }, { kind: 'object', id: i.ids?.[n], name: i.timeline ? 'Timeline' : 'Slicer' }))
})
def<[string, string[], Partial<Omit<SlicerView, 'cache'>>]>('cmd.setSlicerView', (f, [s, ids, patch]) => { const look = slicerLook(patch); return Object.keys(look).length ? [slicerStep(f, s, ids, look)] : null })
def<[string, string[], number]>('cmd.setButtonWidth', (f, [s, ids, width]) => [slicerStep(f, s, ids, { buttonWidth: Math.round(width * 100) / 100 })])
// Where a timeline is scrolled to is looking at it, nothing to repeat.
def<[string, string, Partial<SlicerView>]>('cmd.showTimeline', (f, [s, id, { level }]) => { const now = sheetOf(f, s).props.shapes?.find((x) => x.id === id)?.slicer?.level ?? 'months'; return level && level !== now ? [slicerStep(f, s, [id], { level })] : null })
def<[string, string, SlicerSettings, (Partial<Omit<SlicerView, 'cache'>> & { objectName?: string }) | undefined]>('cmd.setSlicerSettings', (f, [s, id, set, view]) => {
  const { objectName, ...look } = view ?? {}, was = sheetOf(f, s).props.shapes?.find((x) => x.id === id), c = f.wb.props.slicers?.find((x) => x.id === was?.slicer?.cache), same = slicerLook(was?.slicer ?? {}), out: Args = {}
  for (const [k, v] of Object.entries(slicerLook(look))) if (!eq(v, k in same ? same[k] : k === 'caption' || k === 'style' ? null : k !== 'fixed')) out[k] = v
  if ('descending' in set && !!set.descending !== !!c?.descending) out.descending = !!set.descending
  if ('customLists' in set && set.customLists !== c?.customLists) out.customLists = set.customLists !== false
  if ('noData' in set && set.noData !== c?.noData) out.noData = set.noData ?? 'last'
  if ('showDeleted' in set && set.showDeleted !== c?.showDeleted) out.showDeleted = set.showDeleted !== false
  if (set.name !== undefined && set.name.trim() !== c?.name) out.formulaName = set.name.trim()
  const name = objectName?.trim(), renamed = name && name !== (was?.slicer?.name ?? was?.name) ? { name } : {}
  return Object.keys(out).length || 'name' in renamed ? [slicerStep(f, s, [id], out, renamed)] : null
})
/** A view of a slicer cache, for steps on what all its views share. */
function viewOf(f: Facts, cache: string): { s: string; id: string } {
  for (const x of f.wb.sheets) { const hit = x.props.shapes?.find((o) => o.slicer?.cache === cache); if (hit) return { s: x.id, id: hit.id } }
  throw new Error('the slicer is gone')
}
const connect = (f: Facts, cache: string, pivots: readonly string[], force?: boolean): Draft => { const { s, id } = viewOf(f, cache); return slicerStep(f, s, [id], { connect: pivots.map((p) => pivot(f, p).name), ...(force ? { overwrite: true } : {}) }) }
def<[string, string[], { force?: boolean } | undefined]>('cmd.connectSlicer', (f, [cache, pivots, o]) => [connect(f, cache, pivots, o?.force)])
def<[string, string[], { force?: boolean } | undefined]>('cmd.connectPivot', (f, [id, caches, o]) =>
  pivotSlicers(f.wb, id).filter((x) => x.on !== caches.includes(x.id)).map((x) => { const now = slicerConnections(f.wb, x.id).filter((p) => p.on).map((p) => p.id); return connect(f, x.id, x.on ? now.filter((p) => p !== id) : [...now, id], o?.force) }))
def<[string, string, SlicerPick, { force?: boolean } | undefined]>('cmd.pickSlicer', (f, [s, id, pick, o]) => {
  const what: Args = pick === 'clear' ? { choose: 'all' } : 'from' in pick ? { from: serialToIso(Math.min(pick.from, pick.to)).slice(0, 10), to: serialToIso(Math.max(pick.from, pick.to)).slice(0, 10) } : { [pick.toggle ? 'toggle' : 'choose']: pick.items.map((x) => x || '(blank)') }
  return [slicerStep(f, s, [id], { ...what, ...(o?.force ? { overwrite: true } : {}) })]
})

/** What Claude did while the recording runs is a call of the tool API already. */
function fromTool(f: Facts, name: string, args: Args): Translated {
  if (['undo', 'redo'].includes(name)) return 'undo by Claude'
  const own = name === 'apply_operations' ? (args.operations as { tool: string; args: Args }[]) : [{ tool: name, args }]
  const doing = own.filter((o) => !readsOnly(o.tool, o.args))
  if (!doing.length) return null
  return doing.map((o) => {
    const place = o.args.sheet === undefined && !['theme', 'recalculate', 'pivot_table', 'data_source', 'defined_name'].includes(o.tool) && !(typeof o.args.range === 'string' && o.args.range.includes('!')) ? on(f, f.sheetId) : {}
    return step(o.tool, { ...place, ...o.args })
  })
}
export const LIMIT = ACTION_LIMITS.steps
