/**
 * Writes slicers and timelines: for each cache its part, for each sheet the list of its views, and
 * the extensions of worksheet and workbook that point at them. What came from the opened file is the
 * file's own element with only the changed attributes set; an unchanged part keeps its bytes.
 */
import type { ShapeDef } from '../../shapes/types'
import { slicedColumn, slicerCaches, slicerData, slicerTitle } from '../../slicers/state'
import type { SlicerCache } from '../../slicers/types'
import type { Workbook } from '../../model/workbook'
import type { PivotBook } from '../pivot/save'
import { serialToIso, str } from '../pivot/xml'
import { escapeXml } from '../ooxml'
import { encodeXString } from '../strings'
import { REL } from '../preserve/claims'
import { relativeTarget, type OutRel, type PartHandler } from '../preserve/parts'
import type { Keeper } from '../preserve/save'
import { attr, elementsOf, isEl, kid, kidsNamed, local, parseEl, serialize, setAttr, walk, type El } from '../preserve/xml'
import { cacheAttrs, HIDE_EXT, inExtOrder, LISTS, listKind, TABLE_EXT, viewAttrs, X14, X15, type Attrs, type ListKind } from './xml'

const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const text = (s: string) => escapeXml(encodeXString(s))
const attrText = (a: Attrs) => Object.entries(a).map(([k, v]) => (v === undefined ? '' : ` ${k}="${text(v)}"`)).join('')
/** Set what the model changed; the rest of the element is the file's. */
function change(el: El, was: Attrs, now: Attrs): void {
  for (const k of new Set([...Object.keys(was), ...Object.keys(now)])) if (was[k] !== now[k]) setAttr(el, k, now[k] === undefined ? undefined : encodeXString(now[k]!))
}

interface Written { cache: SlicerCache; list: ListKind; /** PivotTables that are in the file. */ pivots: { id: string; name: string; sheetId: string }[]; slicerId?: string }
export interface SlicerView { list: ListKind; name: string }

export class SlicerBook {
  private readonly caches = new Map<string, Written>()
  /** Names of the views by sheet and object: a copied sheet has objects of the same ids. */
  private readonly names = new Map<string, string>()
  /** Views no part has yet, by sheet. */
  private readonly open = new Map<string, ShapeDef[]>()
  /** The kind of list the part being written belongs to. */
  private now: ListKind | undefined
  private readonly data: ReturnType<typeof slicerData>
  private readonly native: { caches: Map<string, SlicerCache>; views: Map<string, { part: string; attrs: string }> }

  constructor(private readonly k: Keeper, private readonly pivots: PivotBook | null) {
    const { wb } = k, kept = k.kept.slicers
    this.native = { caches: new Map([...(kept?.caches ?? [])].map(([part, json]) => [part, JSON.parse(json) as SlicerCache])), views: kept?.views ?? new Map() }
    for (const c of slicerCaches(wb)) { const w = this.writable(wb, c); if (w) this.caches.set(c.id, w) }
    this.data = slicerData(wb, [...this.caches.values()].flatMap((w) => (w.list === 'table' || k.opts.check ? [] : [w.cache.id])))
    const used = new Set<string>(k.foreignSlicers()), lost = new Map<string, number>()
    const all = wb.sheets.flatMap((sheet) => (sheet.props.shapes ?? []).filter((s) => s.slicer).map((s) => ({ sheet, s })))
    // Those of the file keep their names.
    const ofFile = (x: (typeof all)[number]) => Number(this.native.views.has(x.s.id) && !k.sheet(x.sheet.id)?.origin.copy)
    for (const { sheet, s } of all.sort((a, b) => ofFile(b) - ofFile(a))) {
      const w = this.caches.get(s.slicer!.cache)
      if (!w) { lost.set(sheet.name, (lost.get(sheet.name) ?? 0) + 1); continue }
      const base = s.slicer!.name ?? s.name ?? slicerTitle(wb, w.cache)
      let name = base
      for (let i = 1; used.has(name.toLowerCase()); i++) name = `${base} ${i}`
      used.add(name.toLowerCase())
      this.names.set(`${sheet.id}|${s.id}`, name)
      this.open.set(sheet.id, [...(this.open.get(sheet.id) ?? []), s])
    }
    for (const [name, n] of lost) k.lose('slicer', 'Slicers and timelines whose PivotTable or table is gone', name, n)
  }

  private writable(wb: Workbook, cache: SlicerCache): Written | null {
    const list = listKind(cache)
    if (list === 'table') return slicedColumn(wb, cache) ? { cache, list, pivots: [] } : null
    const there = (cache.pivots ?? []).flatMap((id) => { const p = this.pivots?.place(id); return p ? [{ id, ...p }] : [] })
    // One slicer goes with one cache.
    const pivots = there.filter((p) => p.group === there[0].group)
    if (pivots.length < there.length) this.k.lose('slicer', 'Connections of slicers and timelines to PivotTables that have other data now', there.find((p) => p.group !== there[0].group)!.sheet)
    return pivots.length ? { cache, list, pivots, slicerId: pivots[0].group.slicerId } : null
  }

  /** How an object stands in the file; undefined when there is nothing it could filter. */
  view(sheetId: string, s: ShapeDef): SlicerView | undefined {
    const name = this.names.get(`${sheetId}|${s.id}`), w = this.caches.get(s.slicer?.cache ?? '')
    return name !== undefined && w ? { list: w.list, name } : undefined
  }

  // ---- lists of views -----------------------------------------------------------------------------

  /** The extension of a worksheet about to be linked, if it is one of a list. */
  enter(uri: string): void { this.now = (Object.keys(LISTS) as ListKind[]).find((l) => LISTS[l].sheetExt === uri) }

  private take(sheetId: string, list: ListKind): ShapeDef[] {
    const all = this.open.get(sheetId) ?? [], mine = all.filter((s) => this.view(sheetId, s)?.list === list)
    this.open.set(sheetId, all.filter((s) => !mine.includes(s)))
    return mine
  }
  private attrsOf(sheetId: string, s: ShapeDef): Attrs {
    const { cache } = this.caches.get(s.slicer!.cache)!
    return viewAttrs(cache.kind, s.slicer!, this.names.get(`${sheetId}|${s.id}`)!, cache.name, slicerTitle(this.k.wb, cache))
  }

  /** A <slicers> or <timelines> part of the file. */
  readonly list: PartHandler = (xml, p, ctx) => {
    if (ctx.copy) return undefined
    const root = parseEl(xml), before = serialize(root), mine = new Map<string, ShapeDef>(), here = this.now ? this.take(ctx.sheetId, this.now) : []
    const known = new Map([...this.native.views].filter(([, v]) => v.part === p.name).map(([id, v]) => [(JSON.parse(v.attrs) as Attrs).name!.toLowerCase(), { id, was: JSON.parse(v.attrs) as Attrs }]))
    for (const s of here) mine.set(s.id, s)
    root.kids = root.kids.filter((k) => {
      if (!isEl(k)) return true
      const name = attr(k, 'name') ?? '', v = known.get(decode(k, 'name').toLowerCase())
      if (!v) return !this.k.isDeadSlicer(name)
      const s = mine.get(v.id)
      if (!s) return false
      change(k, v.was, this.attrsOf(ctx.sheetId, s))
      mine.delete(v.id)
      return true
    })
    root.kids.push(...[...mine.values()].map((s) => this.viewEl(ctx.sheetId, s, root.name.includes(':') ? root.name.slice(0, root.name.indexOf(':') + 1) : '')))
    return serialize(root) === before ? xml : elementsOf(root).length ? HEAD + serialize(root) : undefined
  }
  private viewEl(sheetId: string, s: ShapeDef, prefix = ''): El {
    return parseEl(`<${prefix}${LISTS[this.view(sheetId, s)!.list].rel}${attrText(this.attrsOf(sheetId, s))}/>`)
  }

  /** Extensions for the views of a sheet that are in no part yet. */
  rest(sheetId: string, part: string, rels: OutRel[]): string[] {
    return (Object.keys(LISTS) as ListKind[]).flatMap((list) => {
      const mine = this.take(sheetId, list), l = LISTS[list]
      if (!mine.length) return []
      const name = this.k.out.free(`${l.part}1.xml`), id = `rIdCellarSlicers${rels.length + 1}`, tag = `${l.rel}s`
      this.k.out.add(name, `${HEAD}<${tag} xmlns="${list === 'timeline' ? X15 : X14}">${mine.map((s) => serialize(this.viewEl(sheetId, s))).join('')}</${tag}>`, l.partType)
      rels.push({ id, type: REL[l.rel], target: relativeTarget(part, name) })
      return [l.sheetList(`xmlns:r="${REL.office}" r:id="${id}"`)]
    })
  }

  // ---- caches ---------------------------------------------------------------------------------------

  /** Is this part of the file one the model has (or had)? */
  owns(part: string): boolean { return this.native.caches.has(part) }

  /** A cache part of the file; undefined when its slicers are gone. */
  readonly cache = (xml: string, part: string): string | undefined => {
    const w = [...this.caches.values()].find((x) => x.cache.native?.part === part)
    if (!w) return undefined
    const root = parseEl(xml), before = serialize(root)
    this.fill(root, w, this.native.caches.get(part)!)
    return serialize(root) === before ? xml : HEAD + serialize(root)
  }

  private fill(root: El, w: Written, was: SlicerCache | null): void {
    const { cache, list } = w, title = slicerTitle(this.k.wb, cache)
    setAttr(root, 'name', encodeXString(cache.name))
    if (decode(root, 'sourceName').toLowerCase() !== title.toLowerCase()) setAttr(root, 'sourceName', encodeXString(title))
    const settings = (el: El) => change(el, was ? cacheAttrs(was) : {}, cacheAttrs(cache))
    if (list === 'table') {
      const link = find(root, 'tableSlicerCache')!, at = slicedColumn(this.k.wb, cache)!, n = this.k.tableNumbers.get(cache.table!)
      setAttr(link, 'tableId', n?.id)
      setAttr(link, 'column', n?.columns[at.index])
      settings(link)
    } else {
      this.fillPivots(root, w)
      if (list === 'pivot') { const tab = find(root, 'tabular')!; settings(tab); if (w.slicerId) setAttr(tab, 'pivotCacheId', w.slicerId); this.fillItems(root, tab, w) } else this.fillState(root, w)
    }
    if (list !== 'timeline') this.hide(root, cache.noData === 'hide')
  }

  private fillPivots(root: El, w: Written): void {
    const tables = kid(root, 'pivotTables')!, now = w.pivots.map((p) => ({ tabId: String(this.k.sheetId(p.sheetId)), name: p.name }))
    const key = (id: string, name: string) => `${id}|${name}`, old = new Map(elementsOf(tables).map((e) => [key(attr(e, 'tabId') ?? '', decode(e, 'name')), e]))
    if (old.size === now.length && now.every((p) => old.has(key(p.tabId, p.name)))) return
    const prefix = tables.name.slice(0, tables.name.length - 'pivotTables'.length)
    tables.kids = now.map((p) => old.get(key(p.tabId, p.name)) ?? { name: `${prefix}pivotTable`, attrs: { tabId: p.tabId, name: text(p.name) }, kids: [] })
  }

  /** The items as the PivotTables were written: a list of positions in the field of their cache. */
  private fillItems(root: El, tab: El, w: Written): void {
    const field = this.pivots?.items(w.pivots[0].id, w.cache.field!)
    if (!field) return // as in the file
    const shown = new Map((this.data[w.cache.id]?.items ?? []).map((x, i) => [x.label.toLowerCase(), { i, data: x.data }]))
    // Without a place among those that show: only older data had them, or the slicer hides them.
    const order = field.items.flatMap((x, i) => (x.calc ? [] : [i])).sort((a, b) => (shown.get(field.items[a].label)?.i ?? 1e9) - (shown.get(field.items[b].label)?.i ?? 1e9) || a - b)
    const hides = w.cache.noData === 'hide', plain = w.cache.noData === 'plain'
    let items = kid(tab, 'items')
    const prefix = tab.name.slice(0, tab.name.length - 'tabular'.length)
    if (!items) tab.kids.push((items = { name: `${prefix}items`, attrs: {}, kids: [] }))
    items.kids = order.map((x) => {
      const at = shown.get(field.items[x].label), none = field.gone.has(x) || (at ? !at.data && !plain : hides)
      return { name: `${prefix}i`, attrs: { x: String(x), ...(field.hidden?.has(x) ? {} : { s: '1' }), ...(none ? { nd: '1' } : {}) }, kids: [] }
    })
    setAttr(items, 'count', items.kids.length)
    void root
  }

  private fillState(root: El, w: Written): void {
    const state = kid(root, 'state')!, line = this.data[w.cache.id]?.line
    if (w.slicerId) setAttr(state, 'pivotCacheId', w.slicerId)
    if (!line || !w.pivots.some((p) => this.pivots?.items(p.id, w.cache.field!))) return // as in the file
    const prefix = state.name.slice(0, state.name.length - 'state'.length)
    const span = (name: string, from: number, to: number): El => {
      const old = kid(state, name), next = { startDate: serialToIso(from), endDate: serialToIso(to) }
      return old && attr(old, 'startDate') === next.startDate && attr(old, 'endDate') === next.endDate ? old : { name: prefix + name, attrs: next, kids: [] }
    }
    setAttr(state, 'filterType', line.from === undefined ? 'unknown' : 'dateBetween')
    const own = [...(line.from === undefined ? [] : [span('selection', line.from, line.to!)]), span('bounds', line.min, line.max + 1)]
    state.kids = [...own, ...elementsOf(state).filter((e) => !['selection', 'bounds'].includes(local(e.name)))]
  }

  private hide(root: El, on: boolean): void {
    let list = kid(root, 'extLst')
    const at = kidsNamed(list, 'ext').find((e) => (attr(e, 'uri') ?? '').toUpperCase() === HIDE_EXT)
    if (!!at === on) return
    if (at) list!.kids = list!.kids.filter((e) => e !== at)
    else {
      if (!list) root.kids.push((list = { name: root.name.replace('slicerCacheDefinition', 'extLst'), attrs: {}, kids: [] }))
      list.kids.push(parseEl(`<x:ext xmlns:x="${MAIN}" uri="{470722E0-AACD-4C17-9CDC-17EF765DBC7E}" xmlns:x15="${X15}"><x15:slicerCacheHideItemsWithNoData/></x:ext>`))
    }
    if (!elementsOf(list).length) root.kids = root.kids.filter((e) => e !== list)
  }

  private skeleton(list: ListKind): El {
    if (list === 'timeline') return parseEl(`<timelineCacheDefinition xmlns="${X15}" name="" sourceName=""><pivotTables/><state minimalRefreshVersion="6" lastRefreshVersion="6" pivotCacheId="0"/></timelineCacheDefinition>`)
    const inner = list === 'table' ? `<extLst><x:ext uri="${TABLE_EXT}" xmlns:x15="${X15}"><x15:tableSlicerCache/></x:ext></extLst>` : '<pivotTables/><data><tabular pivotCacheId="0"/></data>'
    return parseEl(`<slicerCacheDefinition xmlns="${X14}" xmlns:x="${MAIN}" name="" sourceName="">${inner}</slicerCacheDefinition>`)
  }

  /** What the workbook part needs for caches that are not from the file, and the names of all. Call after every table was written. */
  workbook(extLst: string | undefined, rels: OutRel[]): { extLst: string | undefined; names: string } {
    const written = [...this.caches.values()].filter((w) => [...this.k.wb.sheets].some((s) => s.props.shapes?.some((x) => x.slicer?.cache === w.cache.id)))
    const names = written.map((w) => `<definedName name="${text(w.cache.name)}">#N/A</definedName>`).join('')
    const add = new Map<ListKind, string[]>()
    for (const w of written) {
      if (w.cache.native && this.owns(w.cache.native.part)) continue
      const l = LISTS[w.list], root = this.skeleton(w.list), name = this.k.out.free(`${l.cachePart}1.xml`), id = `rIdCellarSlicer${rels.length + 1}`
      this.fill(root, w, null)
      this.k.out.add(name, HEAD + serialize(root), l.cacheType)
      rels.push({ id, type: REL[l.cacheRel], target: relativeTarget('xl/workbook.xml', name) })
      add.set(w.list, [...(add.get(w.list) ?? []), `xmlns:r="${REL.office}" r:id="${id}"`])
    }
    if (!add.size) return { extLst, names }
    const root = parseEl(extLst ?? '<extLst/>')
    for (const [list, ids] of add) {
      const fresh = parseEl(LISTS[list].bookList(ids)), ext = kidsNamed(root, 'ext').find((e) => (attr(e, 'uri') ?? '').toUpperCase() === LISTS[list].bookExt), have = elementsOf(ext)[0]
      // The prefixes of the new entries are declared on the elements they come from.
      if (have) have.kids.push(...elementsOf(elementsOf(fresh)[0]).map((e) => ({ ...e, attrs: { ...fresh.attrs, ...elementsOf(fresh)[0].attrs, ...e.attrs } })).map(({ attrs: { uri: _u, ...attrs }, ...e }) => ({ ...e, attrs })))
      else root.kids.push(fresh)
    }
    root.kids = inExtOrder(kidsNamed(root, 'ext'), (e) => attr(e, 'uri'))
    return { extLst: serialize(root), names }
  }
}

const decode = (el: El, name: string): string => str(el, name) ?? ''
function find(root: El, name: string): El | undefined {
  let hit: El | undefined
  walk(root, (e) => { if (!hit && local(e.name) === name) hit = e })
  return hit
}
