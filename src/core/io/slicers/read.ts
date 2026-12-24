/**
 * Slicers and timelines of an opened file -> WorkbookProps.slicers and drawing objects of kind
 * 'slicer'. Their parts stay in the preservation layer; save.ts writes them back with what changed.
 * Those the app has no model for (of cubes, of PivotTables it only shows, without anything they
 * filter) remain objects of kind 'other' and are kept as they are.
 */
import { newId, type Workbook } from '../../model/workbook'
import type { Sheet } from '../../model/sheet'
import type { TableDef } from '../../model/types'
import type { SlicerCache, SlicerLook, SlicerPart, SlicerStyle, SlicerView } from '../../slicers/types'
import { SLICER_ROW, TIMELINE_LEVELS } from '../../slicers/types'
import { sameName } from '../../pivot/fields'
import { connectedPivots } from '../../slicers/state'
import { readCache, type CacheInfo } from '../pivot/cache'
import { flag, isoToSerial, num, str } from '../pivot/xml'
import { keptParts, keptText } from '../preserve'
import { attr, elementsOf, kid, kidsNamed, local, parseEl, walk, type El } from '../preserve/xml'
import { objectKey } from '../shapes/read'
import { attrColor, NO_BASE, readFont } from '../styleParts'
import { HIDE_EXT, TABLE_EXT, viewAttrs } from './xml'

export async function addNativeSlicers(wb: Workbook): Promise<void> {
  const kept = wb.preserved
  if (!kept) return
  const caches = new Map<string, SlicerCache>(), native = new Map<string, string>(), infos = new Map<string, CacheInfo | null>()
  for (const kind of ['slicerCache', 'timelineCache']) for (const part of keptParts(wb, null, kind)) {
    try {
      const xml = await keptText(wb, part), found = xml && readSlicerCache(wb, part, parseEl(xml), kind === 'timelineCache' ? 'timeline' : 'slicer')
      if (found) { if (found.pivots && found.kind === 'slicer') await readSeen(wb, found, infos); caches.set(found.name.toLowerCase(), found) }
    } catch (e) { console.warn(`${part} was not read:`, e) }
  }
  readStyles(wb)
  if (!caches.size) return
  const views = new Map<string, { part: string; attrs: string }>(), used = new Set<SlicerCache>()
  for (const sheet of wb.sheets) {
    // Views by name; a sheet's objects name theirs.
    const byName = new Map<string, { el: El; part: string; cache: SlicerCache }>()
    for (const kind of ['slicer', 'timeline']) for (const part of keptParts(wb, sheet.id, kind)) {
      const xml = await keptText(wb, part)
      for (const el of xml ? elementsOf(parseEl(xml)) : []) {
        const cache = caches.get((str(el, 'cache') ?? '').toLowerCase()), name = str(el, 'name')
        if (cache && name && (cache.kind === 'timeline') === (kind === 'timeline')) byName.set(name.toLowerCase(), { el, part, cache })
      }
    }
    if (!byName.size || !sheet.props.shapes) continue
    const objects = kept.sheets.get(sheet.id)?.drawing?.objects
    sheet.props.shapes = sheet.props.shapes.map((s) => {
      const raw = s.kind === 'other' ? objects?.find((o) => o.id === s.id) : undefined, name = raw && slicerName(parseEl(raw.xml))
      const hit = name === undefined ? undefined : byName.get(name.toLowerCase())
      if (!raw || !hit) return s
      byName.delete(name!.toLowerCase())
      const { other: _o, ...rest } = s, { cache } = hit, title = cacheTitle(wb, cache), slicer = readView(hit.el, cache, title)
      if (rest.name !== name) slicer.name = name
      const next = { ...rest, kind: 'slicer' as const, slicer }
      raw.was = objectKey(next)
      views.set(s.id, { part: hit.part, attrs: JSON.stringify(viewAttrs(cache.kind, slicer, name!, cache.name, title)) })
      used.add(cache)
      return next
    })
  }
  if (!used.size) return
  for (const c of used) native.set(c.native!.part, JSON.stringify(c))
  wb.props = { ...wb.props, slicers: [...used] }
  kept.slicers = { caches: native, views }
  // Every slicer also is a name without a value; the writer makes those of the model's anew.
  const names = new Set([...used].map((c) => c.name.toLowerCase()))
  if (wb.names.some((n) => names.has(n.name.toLowerCase()))) wb.names = wb.names.filter((n) => !(names.has(n.name.toLowerCase()) && n.formula.replace(/^=/, '') === '#N/A'))
}

/** Which slicer or timeline an object of the drawing shows. */
export function slicerName(el: El): string | undefined {
  let name: string | undefined
  walk(el, (e) => { if (local(e.name) === 'slicer' || local(e.name) === 'timeslicer') name ??= str(e, 'name') })
  return name
}
function cacheTitle(wb: Workbook, c: SlicerCache): string {
  if (c.table === undefined) return c.field ?? ''
  for (const s of wb.sheets) for (const t of s.props.tables) if (t.id === c.table) return t.columns.find((x) => x.id === c.column)?.name ?? ''
  return ''
}

/** Undefined: not one of ours. */
function readSlicerCache(wb: Workbook, part: string, root: El, kind: SlicerCache['kind']): SlicerCache | undefined {
  const name = str(root, 'name'), field = str(root, 'sourceName')
  if (!name || field === undefined) return undefined
  const base = { id: newId('slicer'), name, kind, native: { part } }
  const exts = kidsNamed(kid(root, 'extLst'), 'ext'), ext = (uri: string) => exts.find((e) => (attr(e, 'uri') ?? '').toUpperCase() === uri)
  const settings = (el: El | undefined): Partial<SlicerCache> => {
    const cross = attr(el, 'crossFilter')
    return {
      ...(attr(el, 'sortOrder') === 'descending' ? { descending: true } : {}), ...(flag(el, 'customListSort', true) ? {} : { customLists: false as const }),
      ...(ext(HIDE_EXT) ? { noData: 'hide' as const } : cross === 'none' ? { noData: 'plain' as const } : cross === 'showItemsWithNoData' ? { noData: 'inPlace' as const } : {})
    }
  }
  const link = elementsOf(ext(TABLE_EXT)).find((e) => local(e.name) === 'tableSlicerCache')
  if (link) {
    const at = tableAt(wb, num(link, 'tableId'), num(link, 'column'))
    if (!at || kind === 'timeline') return undefined
    let id = at.table.columns[at.index].id
    if (id === undefined) {
      id = newId('column')
      const columns = at.table.columns.map((c, i) => (i === at.index ? { ...c, id } : c))
      at.sheet.props.tables = at.sheet.props.tables.map((t) => (t === at.table ? { ...t, columns } : t))
    }
    return { ...base, table: at.table.id, column: id, ...settings(link) }
  }
  const tabular = kid(kid(root, 'data'), 'tabular'), entries = kidsNamed(kid(root, 'pivotTables'), 'pivotTable')
  if ((kind === 'slicer' ? !tabular : !kid(root, 'state')) || !entries.length) return undefined
  const sheetOf = new Map(Object.entries(wb.preserved!.book.sheetIds).map(([id, n]) => [Number(n), id]))
  const pivots = entries.map((e) => {
    const def = wb.getSheet(sheetOf.get(num(e, 'tabId') ?? -1) ?? '')?.props.pivots?.find((p) => p.name === str(e, 'name'))
    return def && !def.readOnly && def.native && !def.source.broken ? def : undefined
  })
  if (pivots.some((p) => !p)) return undefined
  return { ...base, pivots: pivots.map((p) => p!.id), field, ...(kind === 'slicer' ? { ...settings(tabular), ...(flag(tabular!, 'showMissing', true) ? {} : { showDeleted: false as const }) } : {}) }
}

/** The items the file lists for the field, also those its data no longer has. */
async function readSeen(wb: Workbook, c: SlicerCache, infos: Map<string, CacheInfo | null>): Promise<void> {
  const def = connectedPivots(wb, c)[0]?.pivot
  if (!def?.cache || def.groups?.some((g) => sameName(g.name, c.field!))) return
  let info = infos.get(def.cache)
  if (info === undefined) { const xml = await keptText(wb, def.cache); infos.set(def.cache, (info = xml ? readCache(xml) : null)) }
  const seen = info?.fields.find((f) => sameName(f.name, c.field!))?.shared.filter((x) => x.calc === undefined).map((x) => x.value)
  if (seen?.length && seen.length <= 5000) c.seen = seen
}

/** A table by its number in the file, and the column with that number. */
function tableAt(wb: Workbook, id: number | undefined, column: number | undefined): { sheet: Sheet; table: TableDef; index: number } | null {
  if (id === undefined || column === undefined) return null
  for (const raw of wb.preserved!.sheets.values()) for (const t of raw.tables) {
    const el = parseEl(t.xml)
    if (num(el, 'id') !== id) continue
    const index = kidsNamed(kid(el, 'tableColumns'), 'tableColumn').findIndex((c) => num(c, 'id') === column)
    for (const sheet of wb.sheets) for (const table of sheet.props.tables) if (table.id === t.id) return index >= 0 && index < table.columns.length ? { sheet, table, index } : null
  }
  return null
}

function readView(el: El, cache: SlicerCache, title: string): SlicerView {
  const v: SlicerView = { cache: cache.id }, caption = str(el, 'caption'), style = str(el, 'style')
  if (caption !== undefined && caption !== title) v.caption = caption
  if (style) v.style = style
  if (cache.kind === 'timeline') {
    v.level = TIMELINE_LEVELS[num(el, 'level') ?? 2] ?? 'months'
    if (!flag(el, 'showHeader', true)) v.header = false
    if (!flag(el, 'showSelectionLabel', true)) v.selectionLabel = false
    if (!flag(el, 'showTimeLevel', true)) v.levelLabel = false
    if (!flag(el, 'showHorizontalScrollbar', true)) v.scrollbar = false
    const scroll = isoToSerial(attr(el, 'scrollPosition') ?? '')
    if (scroll !== undefined) v.scroll = scroll
    return v
  }
  if (!flag(el, 'showCaption', true)) v.header = false
  const columns = num(el, 'columnCount'), height = num(el, 'rowHeight')
  if (columns !== undefined && columns > 1) v.columns = columns
  const px = height === undefined ? SLICER_ROW : Math.round((height / 9525) * 100) / 100
  if (px !== SLICER_ROW && px > 0) v.rowHeight = px
  if (flag(el, 'lockedPosition', false)) v.fixed = true
  return v
}

// ---------------------------------------------------------------------------
// styles
// ---------------------------------------------------------------------------

const PARTS: Record<string, SlicerPart> = {
  wholeTable: 'whole', headerRow: 'header', selectedItemWithData: 'onData', unselectedItemWithData: 'offData', selectedItemWithNoData: 'onNone', unselectedItemWithNoData: 'offNone',
  selectionLabel: 'selection', timeLevel: 'level', periodLabel1: 'period1', periodLabel2: 'period2', selectedTimeBlock: 'blockOn', unselectedTimeBlock: 'blockOff', selectedTimeBlockSpace: 'blockSpace'
}

/** Styles somebody made: outside and header stand among the table styles, the rest in an extension. */
function readStyles(wb: Workbook): void {
  const styles = wb.preserved?.styles
  if (!styles?.ext || !/<(?:[\w.-]+:)?(?:slicer|timeline)Style[\s>]/.test(styles.ext)) return
  const ext = parseEl(styles.ext), looks: El[] = [], out: SlicerStyle[] = []
  const frames = new Map((styles.tableStyles ? kidsNamed(parseEl(styles.tableStyles), 'tableStyle') : []).map((e) => [str(e, 'name')?.toLowerCase(), e]))
  walk(ext, (e) => { if (local(e.name) === 'dxfs') looks.push(...kidsNamed(e, 'dxf')) })
  walk(ext, (e) => {
    const kind = local(e.name) === 'slicerStyle' ? 'slicer' as const : local(e.name) === 'timelineStyle' ? 'timeline' as const : null, name = str(e, 'name')
    if (!kind || !name) return
    const style: SlicerStyle = { name, kind, parts: {} }
    for (const x of kidsNamed(frames.get(name.toLowerCase()), 'tableStyleElement')) { const part = PARTS[attr(x, 'type') ?? ''], xml = styles.dxfs[num(x, 'dxfId') ?? -1]; if (part && xml) style.parts[part] = readLook(parseEl(xml)) }
    walk(e, (x) => { const part = /StyleElement$/.test(local(x.name)) ? PARTS[attr(x, 'type') ?? ''] : undefined, dxf = part && looks[num(x, 'dxfId') ?? -1]; if (part && dxf) style.parts[part] = readLook(dxf) })
    out.push(style)
  })
  if (out.length) wb.props = { ...wb.props, slicerStyles: out }
}
function readLook(dxf: El): SlicerLook {
  const pattern = kid(kid(dxf, 'fill'), 'patternFill'), gradient = kid(kid(dxf, 'fill'), 'gradientFill'), font = kid(dxf, 'font'), border = kid(dxf, 'border'), out: SlicerLook = {}
  const colorOf = (e: El | undefined) => (e ? attrColor(e.attrs) : undefined)
  const fill = pattern ? colorOf(kid(pattern, 'bgColor')) ?? colorOf(kid(pattern, 'fgColor')) : colorOf(kid(kidsNamed(gradient, 'stop')[0], 'color'))
  if (fill) out.fill = fill
  const edge = elementsOf(border).find((e) => attr(e, 'style') && attr(e, 'style') !== 'none')
  if (edge) out.border = colorOf(kid(edge, 'color')) ?? '#000000'
  if (font) {
    const f = readFont(font, NO_BASE)
    if (f.color) out.color = f.color
    if (f.bold) out.bold = true
    if (f.italic) out.italic = true
    if (f.name || f.size) out.font = { ...(f.name ? { name: f.name } : {}), ...(f.size ? { size: f.size } : {}) }
  }
  return out
}
