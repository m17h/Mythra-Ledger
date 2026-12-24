/**
 * Export side: puts preserved content back into the package leanPackage.ts writes. The model always
 * wins; the file's version of something is used as far as the model still says what it said at
 * import, moved to where its cells are now (changes.ts). What can no longer be written correctly is
 * left out and reported as a loss, never written half right: Excel must not have to repair a file.
 */
import { cellKey, formatAddress, keyToAddress, quoteSheetName, formatRange, parseRange, parseSheetRange, type RangeAddress } from '../../model/address'
import type { Sheet } from '../../model/sheet'
import type { Workbook } from '../../model/workbook'
import type { ChartDef, Comment, ConditionalFormat, ConditionalFormatRule, CustomView, ImageDef } from '../../model/types'
import { mapChartRefs } from '../../charts/refs'
import { boxOf, cornersNow, flatten, objectTree, placeInGroup, sheetAxes, type Axes, type ObjectNode, type ObjectRef, type Place } from '../../shapes/place'
import type { ObjectAnchor, ShapeDef } from '../../shapes/types'
import { rectToAnchor } from '../../charts/anchor'
import { CONTROL_NAMES, optionPlaces, type OptionPlace } from '../../shapes/controls'
import { CONTROL_NS, CONTROL_SHAPETYPE, controlEntry, controlParts, type ControlNow, type RawControl } from '../shapes/controls'
import { isThread } from '../../comments'
import { noteAnchor, noteLookKey } from '../commentsXml'
import { addCheckbox } from '../featureBag'
import { chartFingerprint, chartFrameXml, chartParts, chartSpaceXml, newChartSheet, CT_DRAWING } from '../chartsXml'
import { objectKey, objectProps } from '../shapes/read'
import { frameXml, groupBase, mergeObject, mergeProps, objectXml, setBox, type WriteOptions } from '../shapes/write'
import { chartDetails, mergeChartXml, relinkPivot } from '../chartMerge'
import { readClassicChart } from '../chartRead'
import { pivotSourceName } from '../chartWrite'
import { chartSheetXml, type ChartSheetProps } from '../chartSheetXml'
import { followPivot, pivotOfChart } from '../../charts/pivotChart'
import { escapeXml, unescapeXml, unprefixMain } from '../ooxml'
import { themeToXml } from '../themeXml'
import { ruleFormulaToFile } from '../xlsx'
import { formatCellValue } from '../../format'
import { readCache } from '../pivot/cache'
import { sourceOf } from '../pivot/save'
import { Adjuster, History } from './changes'
import { chartKey, idAttr } from './capture'
import { MERGED_SHEET_ELEMENTS, REL, relKind, SHEET_ORDER, WORKBOOK_ORDER } from './claims'
import { PartWriter, type OutRel, type PartContext, type PartHandler } from './parts'
import { encodeXString } from '../strings'
import type { SlicerBook } from '../slicers/save'
import { extUri, inExtOrder } from '../slicers/xml'
import { putBookViews, putViews, shownSheet } from '../viewXml'
import { customSheetViewXml, customViewKey, customWorkbookViewXml } from '../customViewsXml'
import { emptyPackage, type PreservedFrame, type PreservedLoss, type PreservedNote, type PreservedObject, type PreservedPackage, type PreservedRel, type PreservedSheet } from './types'
import { attr, clone, elementsOf, isEl, kid, kidsNamed, local, merge3, parseEl, prefixesOf, serialize, setAttr, setText, sliceKids, textOf, walk, type El } from './xml'

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const NS_MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006'
const X14_CF = '{78C0D931-6437-407D-A8EE-F0AAD7539E65}'
/** Extensions listing slicers / timelines: they do not exist twice, so a copied sheet has none. */
const SLICER_EXT = new Set(['{A8765BA9-456A-4DAB-B4F3-ACF838C121DE}', '{3A4CF648-6AED-40F4-86FF-DC5316D8AED3}', '{7E03D99C-DC04-49D9-9315-930204A7B6E9}'])

export type FileFormat = 'xlsx' | 'xlsm'

export interface KeeperOptions {
  format: FileFormat
  /** Registers a finished <dxf> and returns its index. */
  dxf(xml: string): number
  losses: PreservedLoss[]
  /** Only `losses` is wanted: leave the bytes of parts written as they are out. */
  check?: boolean
}

/** Slicers that filter nothing: Excel files cannot hold them without their PivotTable or table. */
export const SLICERS_GONE = 'Slicers and timelines that are not connected to a PivotTable or table (connect them with Slicer > Report Connections)'

export class Keeper {
  readonly kept: PreservedPackage
  readonly out: PartWriter
  private history: History
  private dxfs = new Map<string, number>()
  private sheets = new Map<string, SheetKeeper>()
  private tableIds = new Set<number>()
  /** Tables filled by a query: the hidden name of the query's range, which Excel compares with the table. */
  private queryNames: { name: string; from: string; to: string; range: string }[] = []
  private deadCaches = new Set<string>()
  private deadSlicers = new Set<string>()
  private deadParts = new Set<string>()
  /** Live PivotTables slicers and timelines are connected to: "tabId|name" in the file -> now. */
  private livePivots = new Map<string, { tabId: number; name: string; cache: string }>()
  /** Items of cache fields that were written anew, per cache part (slicers list them all). */
  private cacheItems = new Map<string, { name: string; items: number; gone: Set<number>; hidden: Set<number> | null }[]>()
  /** Slicers and timelines of the model; set once the PivotTables are written. */
  slicers?: SlicerBook
  /** Names of those the model does not have. */
  private otherSlicers: string[] = []
  foreignSlicers(): string[] { return this.otherSlicers }
  /** The numbers tables and their columns have in the file being written, for the slicers of them. */
  readonly tableNumbers = new Map<string, { id: number; columns: number[] }>()
  /** Id of the generated VML drawing clusters: above every one in the file. */
  private idmap: number

  constructor(readonly wb: Workbook, readonly opts: KeeperOptions) {
    this.kept = wb.preserved ?? emptyPackage(wb)
    this.out = new PartWriter(this.kept, opts.check)
    this.history = new History(this.kept.order, wb.structuralLog)
    this.idmap = Math.max(0, ...[...this.kept.sheets.values()].flatMap((s) => s.vml?.idmaps ?? []))
    this.out.handlers = this.handlers()
  }

  /** Look into the parts that decide whether others can stay. Call before anything else. */
  async prepare(): Promise<void> {
    for (const s of this.wb.sheets) this.sheets.set(s.id, new SheetKeeper(this, s, this.history.origin(s.id), this.history.adjuster(s.id)))
    const alive = new Set<string>()
    const caches = new Map<string, { used: boolean; kept: boolean }>()
    for (const [originId, raw] of this.kept.sheets) {
      const here = [...this.sheets.values()].filter((s) => s.origin.id === originId)
      for (const rel of raw.rels) {
        if (relKind(rel.type) !== 'pivotTable' || !rel.part) continue
        const root = sliceKids(unprefixMain(await this.out.text(rel.part)))
        const live = this.kept.livePivots?.has(rel.part)
        const cache = this.kept.parts.get(rel.part)?.rels.find((r) => relKind(r.type) === 'pivotCacheDefinition')?.part ?? ''
        const c = caches.get(cache) ?? { used: true, kept: false }
        caches.set(cache, c)
        if (live) {
          // The model has this one: io/pivot/save.ts writes it, if it is still there.
          for (const s of this.wb.sheets) for (const p of s.props.pivots ?? []) {
            if (p.native?.part !== rel.part || p.native.copy || !p.output) continue
            // One of the few that become values.
            if (p.native.edited && !(await sourceOf(this.wb, this.out, [p], cache, readCache(await this.out.text(cache)), 'headers'))) continue
            const key = `${Number(this.kept.book.sheetIds[originId])}|${attr(root.open, 'name') ?? ''}`
            alive.add(key)
            this.livePivots.set(key, { tabId: this.sheetId(s.id), name: p.name, cache })
          }
          continue
        }
        const loc = root.kids.find((k) => k.tag === 'location'), ref = loc && attr(parseEl(loc.xml), 'ref')
        for (const s of here) {
          const state = ref ? s.adj.block(ref) : 'gone'
          if (state === 'gone' || state === 'broken') {
            this.deadParts.add(`${rel.part}@${s.sheet.id}`)
            if (state === 'broken') this.lose('pivot', 'PivotTables Mythra Ledger cannot read whose cells you inserted, deleted or moved in part (their values stay; undo that to keep them)', s.sheet.name)
          } else { c.kept = true; if (!s.origin.copy) alive.add(`${this.sheetId(s.sheet.id)}|${attr(root.open, 'name') ?? ''}`) }
        }
      }
    }
    for (const [part, c] of caches) if (part && !c.kept) this.deadCaches.add(part)
    await this.pruneSlicers(alive)
    if (this.wb.props.slicers?.length) {
      const mine = new Set([...(this.kept.slicers?.views.values() ?? [])].map((v) => (JSON.parse(v.attrs) as { name: string }).name.toLowerCase()))
      for (const raw of this.kept.sheets.values()) for (const r of raw.rels) if (/^(slicer|timeline)$/.test(relKind(r.type)) && r.part)
        for (const e of elementsOf(parseEl(await this.out.text(r.part)))) { const name = (attr(e, 'name') ?? '').toLowerCase(); if (!mine.has(name)) this.otherSlicers.push(name) }
    }
    for (const id of this.kept.sheets.keys()) for (const t of this.kept.sheets.get(id)!.tables) this.tableIds.add(Number(attr(parseEl(t.xml), 'id')) || 0)
  }

  /** A slicer whose PivotTables or table are gone would make Excel repair the file. */
  private async pruneSlicers(alive: Set<string>): Promise<void> {
    const deadNames = new Set<string>()
    // id in the file -> table; tables keep that id in the file we write (see SheetKeeper.table).
    const tableOf = new Map([...this.kept.sheets.values()].flatMap((s) => s.tables).map((t) => [attr(parseEl(t.xml), 'id'), t.id]))
    for (const rel of this.kept.book.rels) {
      const kind = relKind(rel.type)
      if ((kind !== 'slicerCache' && kind !== 'timelineCache') || !rel.part) continue
      const root = parseEl(await this.out.text(rel.part))
      const pivots = pivotEntries(root)
      let table: string | undefined
      walk(root, (e) => { if (local(e.name) === 'tableSlicerCache') table = attr(e, 'tableId') })
      const dead = table !== undefined
        ? ![...this.sheets.values()].some((s) => s.sheet.props.tables.some((x) => x.id === tableOf.get(table!)))
        : pivots.length > 0 && !pivots.some((p) => alive.has(`${attr(p, 'tabId')}|${attr(p, 'name')}`))
      if (dead) this.deadParts.add(rel.part)
      // What became of those in the model, the model says.
      if (dead && !this.kept.slicers?.caches.has(rel.part)) deadNames.add(attr(root, 'name') ?? '')
      for (const p of pivots) { const now = this.livePivots.get(`${attr(p, 'tabId')}|${attr(p, 'name')}`); if (now) this.slicerSources.push({ cache: now.cache, field: attr(root, 'sourceName') ?? '' }) }
      if (!dead) for (const p of pivots) if (!alive.has(`${attr(p, 'tabId')}|${attr(p, 'name')}`)) this.deadParts.add(`${rel.part}#${attr(p, 'tabId')}|${attr(p, 'name')}`)
    }
    if (!deadNames.size) return
    let count = 0
    const sheets = new Set<string>()
    for (const s of this.sheets.values()) for (const rel of s.origin.copy ? [] : s.raw?.rels ?? []) {
      const kind = relKind(rel.type)
      if ((kind !== 'slicer' && kind !== 'timeline') || !rel.part) continue
      for (const e of elementsOf(parseEl(await this.out.text(rel.part)))) if (deadNames.has(attr(e, 'cache') ?? '')) { this.deadSlicers.add(attr(e, 'name') ?? ''); count++; sheets.add(s.sheet.name) }
    }
    for (const name of sheets) this.lose('slicer', 'Slicers and timelines whose PivotTable was deleted (they filter nothing any more)', name, sheets.size === 1 ? count : 1)
  }

  /** Adjuster for references of the whole workbook. */
  bookAdjuster(): Adjuster { return this.history.adjuster() }
  /** Fields slicers and timelines filter in the PivotTables of a cache. */
  slicerFields(cachePart: string): string[] { return this.slicerSources.filter((s) => s.cache === cachePart).map((s) => s.field) }
  private slicerSources: { cache: string; field: string }[] = []
  /** The items of a cache as they are written now, for the lists slicers have of them. */
  slicerItems(cachePart: string, fields: { name: string; items: number; gone: Set<number>; hidden: Set<number> | null }[]): void { this.cacheItems.set(cachePart, fields) }

  sheet(id: string): SheetKeeper { return this.sheets.get(id)! }

  lose(kind: string, message: string, sheet?: string, count = 1): void {
    const l = this.opts.losses.find((x) => x.kind === kind && x.message === message)
    if (!l) this.opts.losses.push({ kind, message, count, ...(sheet === undefined ? {} : { sheets: [sheet] }) })
    else { l.count = (l.count ?? 0) + count; if (sheet !== undefined && !l.sheets?.includes(sheet)) (l.sheets ??= []).push(sheet) }
  }

  /** Index of the file's differential format `old` in the new style sheet. Negative: already ours (leanPackage ownDxf). */
  dxf(old: string | undefined): number | undefined {
    if (old === undefined) return undefined
    if (old.startsWith('-')) return Number(old)
    let i = this.dxfs.get(old)
    if (i === undefined) {
      const xml = this.kept.styles?.dxfs[Number(old)]
      if (xml === undefined) return undefined
      this.dxfs.set(old, (i = this.opts.dxf(xml)))
    }
    return i
  }
  /** Re-point every …dxfId attribute below `el` (x14 elements carry their formats themselves). */
  fixDxfs(el: El): void {
    walk(el, (e) => {
      if (e.name.includes(':')) return
      for (const a of Object.keys(e.attrs)) if (/^dxfId$|DxfId$/.test(a)) setAttr(e, a, this.dxf(e.attrs[a]))
    })
  }

  isDeadSlicer(name: string): boolean { return this.deadSlicers.has(name) }
  /** Table and slicer styles, pointing at the new positions of their formats. */
  tableStyles(): string | undefined {
    const xml = this.kept.styles?.tableStyles
    if (!xml) return undefined
    const el = parseEl(xml)
    this.fixDxfs(el)
    return serialize(el)
  }

  nextIdmap(): number { return ++this.idmap }
  private controlParts = 0
  nextControl(): number { return ++this.controlParts }

  tableId(own: number | undefined, taken: Set<number>): number {
    let id = own && !taken.has(own) ? own : 1
    while (taken.has(id) || (id !== own && this.tableIds.has(id))) id++
    taken.add(id)
    return id
  }

  private xlsx = () => this.opts.format === 'xlsx'
  /** Names of macros stay unless the macros themselves are left out: an .xlsx can name those of another workbook. */
  get dropsMacros(): boolean { return this.xlsx() && this.kept.macros }

  /** Point a slicer or timeline at its PivotTables as they are named now, and list the items they have. */
  private syncSlicer(root: El): boolean {
    let changed = false, cache: string | undefined
    for (const p of pivotEntries(root)) {
      const now = this.livePivots.get(`${attr(p, 'tabId')}|${attr(p, 'name')}`)
      if (!now) continue
      cache ??= now.cache
      if (attr(p, 'tabId') === String(now.tabId) && attr(p, 'name') === now.name) continue
      setAttr(p, 'tabId', now.tabId)
      setAttr(p, 'name', now.name)
      changed = true
    }
    const field = cache === undefined ? undefined : this.cacheItems.get(cache)?.find((f) => f.name.toLowerCase() === (attr(root, 'sourceName') ?? '').toLowerCase())
    if (!field) return changed
    walk(root, (e, parent) => {
      if (local(e.name) !== 'items' || !parent || local(parent.name) !== 'tabular') return
      const seen = new Set<number>()
      e.kids = elementsOf(e).filter((i) => { const x = Number(attr(i, 'x') ?? 0); seen.add(x); return x < field.items })
      for (let x = 0; x < field.items; x++) if (!seen.has(x)) e.kids.push({ name: e.name.replace(/items$/, 'i'), attrs: { x: String(x) }, kids: [] })
      for (const i of elementsOf(e)) {
        const x = Number(attr(i, 'x') ?? 0)
        setAttr(i, 's', field.hidden?.has(x) ? undefined : 1)
        setAttr(i, 'nd', field.gone.has(x) ? 1 : undefined)
      }
      setAttr(e, 'count', e.kids.length)
      changed = true
    })
    return changed
  }

  // ---- parts with references in them --------------------------------------------------------------

  private handlers(): Record<string, PartHandler> {
    const bag = this.kept.styles?.bag
    const refs: PartHandler = (xml, _p, ctx) => {
      const names = this.kept.book.chartNames
      if (ctx.adj.idle && !names) return xml
      const root = parseEl(xml)
      let changed = false
      walk(root, (e) => { if (local(e.name) === 'f') { const f = textOf(e), g = ctx.adj.formula(names?.[f] ?? f); if (g !== f) { setText(e, g); changed = true } } })
      return changed ? prolog(root) : xml
    }
    const chart: PartHandler = (xml, p, ctx) => this.charts.get(`${p.name}@${ctx.sheetId}`) ?? refs(xml, p, ctx)
    const chartsheet: PartHandler = (xml, p, ctx) => this.tabs.get(ctx.sheetId) ?? tab(xml, p, ctx)
    const slicers: PartHandler = (xml, p, ctx) => {
      if (ctx.copy) return undefined
      if (this.slicers) return this.slicers.list(xml, p, ctx)
      if (!this.deadSlicers.size) return xml
      const root = parseEl(xml)
      const before = root.kids.length
      root.kids = root.kids.filter((k) => !isEl(k) || !this.deadSlicers.has(attr(k, 'name') ?? ''))
      return root.kids.length === before ? xml : elementsOf(root).length ? prolog(root) : undefined
    }
    const slicerCache: PartHandler = (xml, p) => {
      if (this.slicers?.owns(p.name)) return this.slicers.cache(xml, p.name)
      if (this.deadParts.has(p.name)) return undefined
      const root = parseEl(xml)
      let changed = false
      walk(root, (e) => {
        if (local(e.name) !== 'pivotTables') return
        const n = e.kids.length
        e.kids = e.kids.filter((k) => !isEl(k) || !this.deadParts.has(`${p.name}#${attr(k, 'tabId')}|${attr(k, 'name')}`))
        changed ||= e.kids.length !== n
      })
      changed = this.syncSlicer(root) || changed
      return changed ? prolog(root) : xml
    }
    // The sheet shown first is always one of the model's; two selected tabs would open as a group.
    const tab: PartHandler = (xml) => xml.replace(/(<(?:[\w.-]+:)?sheetView\b[^>]*?)\s+tabSelected="[^"]*"/g, '$1')
    return {
      FeaturePropertyBag: (xml) => (bag && bag.checkbox === undefined && this.wb.styles.all().some((s) => s.checkbox) ? addCheckbox(xml) : xml),
      chartsheet,
      dialogsheet: tab,
      xlMacrosheet: tab,
      xlIntlMacrosheet: tab,
      chart,
      chartEx: chart,
      slicer: slicers,
      timeline: slicers,
      slicerCache,
      timelineCache: slicerCache,
      pivotTable: (xml, p, ctx) => {
        if (this.kept.livePivots?.has(p.name) || this.deadParts.has(`${p.name}@${ctx.sheetId}`)) return undefined
        const root = parseEl(unprefixMain(xml)), loc = kid(root, 'location')
        const ref = loc && attr(loc, 'ref')
        if (ref) setAttr(loc, 'ref', ctx.adj.block(ref))
        this.fixDxfs(root)
        return prolog(root)
      },
      queryTable: (xml, _p, ctx) => {
        const root = parseEl(xml), table = ctx.table, name = attr(root, 'name')
        if (!table) return xml
        const changed = queryFields(root, table)
        const range = parseRange(attr(table, 'ref')!)!
        // The name covers what the query fills: not the totals, not columns added at either side.
        const bound = elementsOf(kid(kid(root, 'queryTableRefresh'), 'queryTableFields')).map((f) => f.attrs.dataBound !== '0')
        if (bound.includes(true)) range.end.col -= bound.length - 1 - bound.lastIndexOf(true)
        if (bound.includes(true)) range.start.col += bound.indexOf(true)
        if (Number(attr(table, 'totalsRowCount') ?? 0) > 0) range.end.row--
        if (name) this.queryNames.push({ name, from: [...this.kept.sheets].find(([, s]) => s.tables.some((t) => attr(parseEl(t.xml), 'id') === attr(table, 'id')))?.[0] ?? ctx.sheetId, to: ctx.sheetId, range: absolute(range) })
        return changed ? prolog(root) : xml
      },
      pivotCacheDefinition: (xml) => {
        const adj = this.history.adjuster()
        // A PivotTable on a table names it.
        const renamed = new Map([...this.kept.sheets.values()].flatMap((s) => s.tables).flatMap((t) => {
          const now = this.wb.sheets.flatMap((s) => s.props.tables).find((x) => x.id === t.id)?.name, was = attr(parseEl(t.xml), 'displayName')
          return now && was && now !== was ? [[was.toLowerCase(), now] as const] : []
        }))
        if (adj.idle && !renamed.size) return xml
        // Records can be large, but the definition is small; still only touch the source element.
        return xml.replace(/<(?:[\w.-]+:)?worksheetSource\b[^>]*>/, (tag) => {
          const el = parseEl(tag.endsWith('/>') ? tag : tag.replace(/>$/, '/>')), sheet = attr(el, 'sheet'), ref = attr(el, 'ref')
          const table = !sheet && !ref ? renamed.get((attr(el, 'name') ?? '').toLowerCase()) : undefined
          if (idAttr(el) || (!sheet && !table)) return tag
          if (table) { setAttr(el, 'name', table); const next = serialize(el); return tag.endsWith('/>') ? next : next.replace(/\/>$/, '>') }
          if (!sheet || adj.idle) return tag
          const f = adj.formula(`${quoteSheetName(sheet)}!${ref ?? 'A1'}`), at = parseSheetRange(f)
          if (!at?.sheet) return tag
          setAttr(el, 'sheet', at.sheet)
          if (ref) setAttr(el, 'ref', formatRange(at.range))
          const next = serialize(el)
          return tag.endsWith('/>') ? next : next.replace(/\/>$/, '>')
        })
      },
      ctrlProp: (xml, _p, ctx) => {
        const root = parseEl(xml)
        for (const a of ['fmlaLink', 'fmlaRange', 'fmlaTxbx', 'fmlaGroup', 'fmlaPict']) if (root.attrs[a]) setAttr(root, a, ctx.adj.formula(attr(root, a)!))
        if (this.dropsMacros) delete root.attrs.fmlaMacro
        return prolog(root)
      },
    }
  }

  // ---- charts ---------------------------------------------------------------------------------------

  /** Chart parts as they are now, by `part@sheet` (see chart()). */
  private charts = new Map<string, string>()
  /** Chart sheets with other settings than in the file, by sheet. */
  private tabs = new Map<string, string>()

  /**
   * Bring the file's part of a chart up to date and have it written so. Undefined when nothing of
   * the part fits the chart any more: it needs a new one.
   */
  async chart(part: string, ctx: PartContext, read: string, def: ChartDef, where: string): Promise<string | undefined> {
    const p = this.kept.parts.get(part)
    if (!p) return undefined
    this.charts.delete(`${part}@${ctx.sheetId}`)
    const raw = this.out.handlers.chart(await this.out.text(part), p, ctx)!
    const file = { ...(JSON.parse(read) as ChartDef), id: def.id, anchor: def.anchor }
    const was = ctx.adj.idle ? file : mapChartRefs(file, (s) => ctx.adj.formula(s))
    const home = pivotOfChart(this.wb, def)
    // A report laid out anew has other series; otherwise the file's own references to it are right.
    const relaid = !!home && (!home.pivot.native || !!home.pivot.native.edited)
    let xml: string | null = raw
    if (relaid || chartKey(was) !== chartKey(def)) {
      const found = readClassicChart(raw)
      const plain = (d: ChartDef): ChartDef => ({ ...d, pivot: undefined })
      const now = relaid ? followPivot(this.wb, def) : def
      xml = mergeChartXml({ raw, was: plain(was), now: plain(now), write: (d) => chartSpaceXml(this.wb, ctx.sheetId, d), axisIds: found?.axisIds ?? {}, series: found?.series ?? [] })
    }
    const lost = chartDetails(raw)
    if (xml === null) {
      if (lost.length) this.lose('chart', `Details of charts you changed to another type here: ${lost.join(', ')}`, where)
      return undefined
    }
    if (lost.includes('3-D view') && !chartDetails(xml).includes('3-D view')) this.lose('chart', 'The 3-D view of charts you changed to another type here (undo that to keep it)', where)
    const buttons = def.pivot && (def.pivot.buttons !== false) !== (was.pivot?.buttons !== false) ? def.pivot.buttons !== false : undefined
    xml = relinkPivot(xml, home ? { name: pivotSourceName(home.sheet.name, home.pivot.name), buttons } : def.pivot ? undefined : null)
    this.charts.set(`${part}@${ctx.sheetId}`, xml)
    return xml
  }

  /**
   * The part of a chart sheet, for the workbook's relationships. The file's own while there is one,
   * with the chart as it is now.
   */
  async chartSheet(sheet: Sheet, target: string, chartNumber: () => number, drawing: () => string): Promise<string> {
    const def = sheet.props.charts[0], origin = this.history.origin(sheet.id), selected = Array.from({ length: this.windows + 1 }, (_, i) => this.activeSheet(i) === sheet.id)
    const f = this.kept.book.foreign.find((x) => x.model?.id === origin.id), ctx: PartContext = { sheetId: sheet.id, adj: this.history.adjuster(sheet.id), copy: origin.copy }
    if (f?.model && (await this.chart(f.model.part, ctx, f.model.was, def, sheet.name)) !== undefined) {
      const was = JSON.parse(f.model.props) as ChartSheetProps, now: ChartSheetProps = { tabColor: sheet.props.tabColor, print: sheet.props.print }
      if (JSON.stringify(now) !== f.model.props) {
        const raw = parseEl(unprefixMain(await this.out.text(f.rel.part!)))
        const own = (p: ChartSheetProps) => { const el = parseEl(chartSheetXml(p, 'x')); el.kids = elementsOf(el).filter((k) => !['sheetViews', 'drawing'].includes(local(k.name))); return el }
        this.tabs.set(sheet.id, prolog(merge3(raw, own(was), own(now), { order: { chartsheet: CHARTSHEET_ORDER } })))
      }
      const text = this.tabs.get(sheet.id) ?? unprefixMain(await this.out.text(f.rel.part!))
      this.tabs.set(sheet.id, text.replace(/<sheetViews>.*?<\/sheetViews>/s, (xml) => {
        const el = parseEl(xml), had = elementsOf(el)
        el.kids = selected.map((on, i) => {
          const v = had.find((x) => Number(attr(x, 'workbookViewId') ?? 0) === i) ?? { name: 'sheetView', attrs: { workbookViewId: String(i), zoomToFit: '1' }, kids: [] }
          setAttr(v, 'tabSelected', on ? 1 : undefined)
          return v
        })
        return serialize(el)
      }))
      const name = await this.out.part(f.rel, ctx)
      if (name) return name
    }
    for (const c of newChartSheet(this.wb, sheet, target, chartNumber(), drawing(), selected)) this.out.add(c.name, c.data, c.type)
    return target
  }

  // ---- workbook -----------------------------------------------------------------------------------

  /** sheetId attribute of a model sheet (stable: slicers, custom views and macros refer to it). */
  sheetId(id: string): number {
    return Number(this.ids().get(id))
  }
  private idCache?: Map<string, number>
  private ids(): Map<string, number> {
    if (this.idCache) return this.idCache
    const out = new Map<string, number>()
    const used = new Set(this.kept.book.foreign.filter((f) => !f.model).map((f) => Number(f.sheetId)))
    for (const s of this.wb.sheets) { const n = Number(this.kept.book.sheetIds[s.id]); if (n > 0 && !used.has(n)) { out.set(s.id, n); used.add(n) } }
    let next = Math.max(0, ...used)
    for (const s of this.wb.sheets) if (!out.has(s.id)) out.set(s.id, ++next)
    out.set('', ++next) // the metadata sheet
    return (this.idCache = out)
  }

  /** Workbook part, its relationships and the package-level ones. */
  async workbook(w: { sheets: { id: string; name: string; state: string; rid: string }[]; names: string; calc: string; rels: OutRel[]; pivotCaches?: string; externals?: { rid?: string; part?: string }[] }): Promise<{ xml: string; rels: OutRel[]; root: OutRel[] }> {
    const book = this.kept.book, ctx: PartContext = { sheetId: '', adj: this.history.adjuster(), copy: false }
    const rels = [...w.rels]
    const ids = new Map<string, string>()
    let n = 0
    const link = async (rel: PreservedRel): Promise<string | undefined> => {
      const out = await this.out.relate(rel, `rIdKept${++n}`, 'xl/workbook.xml', ctx)
      if (!out) return undefined
      rels.push(out)
      ids.set(rel.id, out.id)
      return out.id
    }
    for (const r of book.rels) {
      if (relKind(r.type) === 'vbaProject' && this.dropsMacros) continue
      if (r.part && this.deadCaches.has(r.part)) continue
      await link(r)
    }
    // Tabs: the model's sheets, with chart / macro sheets behind the sheet they stood behind.
    const tabs: { id?: string; xml: string }[] = []
    const names = new Set(this.wb.sheets.map((s) => s.name.toLowerCase()))
    const foreign = async (after: string | undefined) => {
      for (const f of book.foreign) {
        if (f.model) continue // one of the model's sheets
        // Behind the sheet it stood behind, or the nearest one before that which is still there.
        let at = this.kept.order.findIndex((o) => o.id === f.after)
        while (at >= 0 && !this.wb.getSheet(this.kept.order[at].id)) at--
        const anchor = this.kept.order[at]?.id
        if (anchor !== after || (this.dropsMacros && /macrosheet$/i.test(f.rel.type))) continue
        const rid = await link(f.rel)
        if (!rid) continue
        let name = f.name
        for (let i = 2; names.has(name.toLowerCase()); i++) name = `${f.name.slice(0, 26)} (${i})`
        names.add(name.toLowerCase())
        tabs.push({ xml: `<sheet sheetId="${f.sheetId}" name="${escapeXml(name)}"${f.state ? ` state="${f.state}"` : ''} r:id="${rid}"/>` })
      }
    }
    await foreign(undefined)
    for (const s of w.sheets) {
      if (!s.id) tabs.push({ xml: `<sheet sheetId="${this.sheetId('')}" name="${escapeXml(s.name)}" state="${s.state}" r:id="${s.rid}"/>` })
      else { tabs.push({ id: s.id, xml: `<sheet sheetId="${this.sheetId(s.id)}" name="${escapeXml(s.name)}" state="${s.state}" r:id="${s.rid}"/>` }); await foreign(s.id) }
    }
    const position = (id: string | undefined) => tabs.findIndex((t) => t.id === id)
    // Names were written with the model's sheet index.
    const scoped = (id: string) => ` localSheetId="${this.wb.sheets.findIndex((s) => s.id === id)}"`
    let ranges = w.names
    for (const q of this.queryNames) {
      const mine = new RegExp(`<definedName name="${escapeXml(q.name).replace(/[^\w]/g, '\\$&')}"(?:${scoped(q.from)}|${scoped(q.to)})(?=[ >])[^>]*>[^<]*</definedName>`, 'gi')
      ranges = ranges.replace(mine, '') + `<definedName name="${escapeXml(q.name)}"${scoped(q.to)} hidden="1">${escapeXml(`${quoteSheetName(this.wb.getSheet(q.to)!.name)}!${q.range}`)}</definedName>`
    }
    const defined = ranges.replace(/ localSheetId="(\d+)"/g, (_m, i: string) => ` localSheetId="${position(this.wb.sheets[Number(i)]?.id)}"`) +
      book.builtinNames.flatMap((b) => {
        const scope = b.scope === undefined ? '' : this.wb.getSheet(b.scope) ? ` localSheetId="${position(b.scope)}"` : null
        const formula = ctx.adj.formula(b.formula)
        // An advanced filter made here has the name already (it can exist once per sheet).
        if (scope && w.names.includes(`<definedName name="${b.name}" localSheetId="${this.wb.sheets.findIndex((s) => s.id === b.scope)}"`)) return []
        return scope === null || (formula !== b.formula && formula.includes('#REF!')) ? [] : [`<definedName name="${b.name}"${scope}${attrText(b.attrs)}>${escapeXml(formula)}</definedName>`]
      }).join('')
    const parts: { tag: string; xml: string }[] = [{ tag: 'sheets', xml: `<sheets>${tabs.map((t) => t.xml).join('')}</sheets>` }, { tag: 'calcPr', xml: w.calc }]
    if (defined) parts.push({ tag: 'definedNames', xml: `<definedNames>${defined}</definedNames>` })
    const relPrefix = new Set(['r', ...Object.entries(book.root).filter(([, v]) => v === REL.office).map(([k]) => k.slice(6))])
    for (const e of book.elements) {
      const el = parseEl(e.xml)
      if (e.tag === 'calcPr') { parts.find((p) => p.tag === 'calcPr')!.xml = w.calc.replace('/>', `${attrText(el.attrs)}/>`); continue }
      if (e.tag === 'workbookPr') setAttr(el, 'updateLinks', this.wb.props.updateLinks)
      if (e.tag === 'bookViews') this.putBookViews(el, position)
      if (e.tag === 'customWorkbookViews') el.kids = elementsOf(el).filter((v) => !this.staleView(v, undefined))
      if (e.tag === 'customWorkbookViews') for (const v of elementsOf(el)) if (![...this.ids().values()].includes(Number(v.attrs.activeSheetId))) setAttr(v, 'activeSheetId', this.sheetId(this.activeSheet()))
      if (!this.linkIds(el, ids, relPrefix) || (e.tag === 'customWorkbookViews' && !elementsOf(el).length)) continue
      parts.push({ tag: e.tag, xml: serialize(el) })
    }
    const views = (this.wb.props.customViews ?? []).filter((v) => !this.keptView(v, undefined)).map((v) => customWorkbookViewXml(v, this.sheetId(v.sheetId && this.wb.getSheet(v.sheetId) ? v.sheetId : this.activeSheet()))).join('')
    if (views) {
      const had = parts.find((p) => p.tag === 'customWorkbookViews')
      if (had) had.xml = had.xml.replace(/<\/[^>]*>$/, (end) => views + end)
      else parts.push({ tag: 'customWorkbookViews', xml: `<customWorkbookViews>${views}</customWorkbookViews>` })
    }
    if (this.slicers) {
      const ext = parts.find((p) => p.tag === 'extLst'), added = this.slicers.workbook(ext?.xml, rels)
      if (ext && added.extLst) ext.xml = added.extLst
      else if (added.extLst) parts.push({ tag: 'extLst', xml: added.extLst })
      const named = parts.find((p) => p.tag === 'definedNames')
      if (named) named.xml = named.xml.replace('</definedNames>', () => `${added.names}</definedNames>`)
      else if (added.names) parts.push({ tag: 'definedNames', xml: `<definedNames>${added.names}</definedNames>` })
    }
    if (this.wb.props.updateLinks && !parts.some((p) => p.tag === 'workbookPr')) parts.push({ tag: 'workbookPr', xml: `<workbookPr updateLinks="${this.wb.props.updateLinks}"/>` })
    if (w.externals?.length) {
      const refs = w.externals.map((e) => e.rid ?? ids.get(book.rels.find((r) => r.part === e.part)?.id ?? '')).filter(Boolean)
      parts.push({ tag: 'externalReferences', xml: `<externalReferences>${refs.map((id) => `<externalReference xmlns:r="${REL.office}" r:id="${id}"/>`).join('')}</externalReferences>` })
    }
    if (w.pivotCaches) {
      const had = parts.find((p) => p.tag === 'pivotCaches')
      if (had) had.xml = had.xml.replace(/<\/[^>]*>$/, (end) => w.pivotCaches + end)
      else parts.push({ tag: 'pivotCaches', xml: `<pivotCaches>${w.pivotCaches}</pivotCaches>` })
    }
    if (!parts.some((p) => p.tag === 'bookViews')) { const el = parseEl('<bookViews><workbookView/></bookViews>'); this.putBookViews(el, position); parts.push({ tag: 'bookViews', xml: serialize(el) }) }
    parts.sort((a, b) => WORKBOOK_ORDER.indexOf(a.tag) - WORKBOOK_ORDER.indexOf(b.tag))
    const root: OutRel[] = []
    for (const r of this.kept.rootRels) { const o = await this.out.relate(r, `rIdKept${++n}`, 'x', ctx); if (o) root.push(o) }
    return { xml: `<workbook xmlns="${MAIN}" ${rootAttrs(book.root)}>${parts.map((p) => p.xml).join('')}</workbook>`, rels, root }
  }

  /** Is the file's own text of a custom view (its part in a sheet, or its entry in the workbook) still right? */
  keptView(v: CustomView, sheetId: string | undefined): boolean {
    const was = this.kept.book.customViews?.[v.id]
    return !!was && (sheetId === undefined ? was.name === v.name : was.sheets[sheetId] === customViewKey(v, sheetId))
  }
  /** An element of the file that belongs to a custom view which is gone or has changed. */
  staleView(el: El, sheetId: string | undefined): boolean {
    const id = (attr(el, 'guid') ?? '').replace(/[{}]/g, '').toUpperCase()
    if (!this.kept.book.customViews?.[id]) return false
    const v = this.wb.props.customViews?.find((x) => x.id === id)
    return !v || !this.keptView(v, sheetId)
  }
  /** Parts of the custom views in a sheet, those the file has no text for. */
  sheetViews(sheet: Sheet): string {
    return (this.wb.props.customViews ?? []).filter((v) => v.sheets[sheet.id] && !this.keptView(v, sheet.id)).map((v) => customSheetViewXml(v, v.sheets[sheet.id], (d) => -1 - this.opts.dxf(d))).join('')
  }

  /** Windows the file has besides the first. */
  get windows(): number { return this.wb.props.windows ? this.wb.props.windows.length - 1 : this.kept.book.windowSheets?.length ?? 0 }
  private putBookViews(el: El, position: (id: string) => number): void {
    const tab = (i: number) => Math.max(0, position(this.activeSheet(i)))
    if (this.wb.props.windows) putBookViews(el, this.wb.props.windows, tab)
    else elementsOf(el).forEach((v, i) => { setAttr(v, 'activeTab', tab(i) || undefined); delete v.attrs.firstSheet })
  }

  /** The sheet shown when the file opens (in its nth window). */
  activeSheet(window = 0): string {
    const { activeSheet, windowSheets } = this.kept.book
    return shownSheet(this.wb, window, window ? windowSheets?.[window - 1] : activeSheet)
  }

  /**
   * Replace relationship ids below `el`; elements naming a dropped relationship go, and so do lists
   * left empty by that. False when `el` itself has to go.
   */
  linkIds(el: El, ids: Map<string, string>, prefixes: Set<string>): boolean {
    const rels = new Set([...prefixes, ...prefixesOf(el, REL.office)])
    const visit = (e: El): boolean => {
      for (const [a, v] of Object.entries(e.attrs)) {
        const colon = a.indexOf(':')
        if (colon < 0 || !rels.has(a.slice(0, colon)) || v === '') continue
        const id = ids.get(v)
        if (id === undefined) return false
        e.attrs[a] = id
      }
      const before = elementsOf(e).length
      e.kids = e.kids.filter((k) => !isEl(k) || visit(k))
      return !before || elementsOf(e).length > 0
    }
    return visit(el)
  }

  /** Attributes of a defined name the model has no field for. */
  nameAttrs(name: string, scope: string | undefined): string {
    const a = this.kept.book.nameAttrs[`${scope ?? ''}|${name.toLowerCase()}`]
    if (!a) return ''
    const { xlm: _x, vbProcedure: _v, function: _f, functionGroupId: _g, ...plain } = a
    return attrText(this.dropsMacros ? plain : a)
  }

  async theme(): Promise<{ xml: Uint8Array; rels: OutRel[] } | undefined> {
    const part = this.kept.theme && this.kept.parts.get(this.kept.theme)
    if (!part) return undefined
    const rels: OutRel[] = []
    for (const r of part.rels) { const o = await this.out.relate(r, r.id, 'xl/theme/theme1.xml', { sheetId: '', adj: new Adjuster([]), copy: false }); if (o) rels.push(o) }
    const bytes = await this.out.bytes(part.name), raw = new TextDecoder().decode(bytes), xml = themeToXml(this.wb.theme, raw)
    return { xml: xml === raw ? bytes : new TextEncoder().encode(xml), rels }
  }
}

/**
 * For each column, its place in the old list (-1: new). Columns pair up by name; those between two
 * paired neighbours, when there are as many now as before, are the same ones renamed.
 */
function pairColumns(was: string[], now: string[]): number[] {
  const out = now.map((n) => was.indexOf(n))
  for (let i = 0; i < now.length; i++) {
    if (out[i] >= 0) continue
    let end = i
    while (end < now.length && out[end] < 0) end++
    const from = i ? out[i - 1] + 1 : 0, to = end < now.length ? out[end] : was.length
    if (to - from === end - i) for (let k = i; k < end; k++) if (!out.includes(from + k - i)) out[k] = from + k - i
    i = end
  }
  return out
}

/** The fields of a query table are its table's columns, one for one: anything else keeps Excel from opening the file. */
function queryFields(root: El, table: El): boolean {
  const refresh = kid(root, 'queryTableRefresh'), list = kid(refresh, 'queryTableFields')
  const headers = attr(table, 'headerRowCount') !== '0'
  const changed = headers === (attr(root, 'headers') === '0')
  if (changed) setAttr(root, 'headers', headers ? undefined : 0)
  if (changed && refresh) setAttr(refresh, 'headersInLastRefresh', headers ? undefined : 0)
  if (!refresh || !list) return changed
  const columns = kidsNamed(kid(table, 'tableColumns'), 'tableColumn'), fields = elementsOf(list)
  if (columns.map((c) => c.attrs.queryTableFieldId).join() === fields.map((f) => f.attrs.id).join()) return changed
  const byId = new Map(fields.map((f) => [f.attrs.id, f]))
  // A column the query does not fill is there as an unbound field; one that is gone is on a list of its own.
  const next = columns.map((c): El => byId.get(c.attrs.queryTableFieldId) ?? { name: list.name.replace('queryTableFields', 'queryTableField'), attrs: { id: c.attrs.queryTableFieldId, dataBound: '0', tableColumnId: c.attrs.id }, kids: [] })
  const gone = fields.filter((f) => !next.includes(f) && f.attrs.name !== undefined && f.attrs.dataBound !== '0')
  list.kids = next
  setAttr(list, 'count', next.length)
  if (gone.length) {
    let out = kid(refresh, 'queryTableDeletedFields')
    if (!out) refresh.kids.splice(refresh.kids.indexOf(list) + 1, 0, (out = { name: list.name.replace('Fields', 'DeletedFields'), attrs: {}, kids: [] }))
    out.kids.push(...gone.map((f): El => ({ name: list.name.replace('queryTableFields', 'deletedField'), attrs: { name: f.attrs.name }, kids: [] })))
    setAttr(out, 'count', elementsOf(out).length)
  }
  const bound = next.map((f) => f.attrs.dataBound !== '0')
  setAttr(refresh, 'unboundColumnsLeft', Math.max(0, bound.indexOf(true)) || undefined)
  setAttr(refresh, 'unboundColumnsRight', bound.length - 1 - bound.lastIndexOf(true) || undefined)
  setAttr(refresh, 'nextId', Math.max(Number(refresh.attrs.nextId) || 1, ...next.map((f) => Number(f.attrs.id) + 1)))
  return true
}

const FILTER_MERGE = {
  order: { sheetPr: ['tabColor', 'outlinePr', 'pageSetUpPr'], autoFilter: ['filterColumn', 'sortState', 'extLst'], table: ['autoFilter', 'sortState', 'tableColumns', 'tableStyleInfo', 'extLst'] },
  atomic: new Set(['filterColumn', 'sortState'])
}
const filterKey = (e: El) => (local(e.name) === 'filterColumn' ? `filterColumn${e.attrs.colId}` : local(e.name))
/** Renumber the criteria of an <autoFilter>; `to` gives a column's new place, undefined when it is gone. */
function moveFilterColumns(filter: El | undefined, to: (colId: number) => number | undefined): void {
  if (!filter) return
  filter.kids = filter.kids.filter((c) => {
    if (!isEl(c) || local(c.name) !== 'filterColumn') return true
    const next = to(Number(c.attrs.colId))
    if (next !== undefined) setAttr(c, 'colId', next)
    return next !== undefined
  })
}
function sortFilterColumns(filter: El | undefined): void {
  if (!filter) return
  const id = (k: El['kids'][number]) => (isEl(k) && local(k.name) === 'filterColumn' ? Number(k.attrs.colId) : Infinity)
  filter.kids = filter.kids.map((k, i) => ({ k, i })).sort((a, b) => (id(a.k) === id(b.k) ? a.i - b.i : id(a.k) - id(b.k))).map((x) => x.k)
}
const absolute = (r: RangeAddress) => formatRange(r).replace(/[A-Z]+|\d+/g, '$$$&')
const attrText = (a: Record<string, string>) => Object.entries(a).map(([k, v]) => ` ${k}="${v}"`).join('')
const rootAttrs = (a: Record<string, string>) => attrText({ 'xmlns:r': REL.office, ...a }).trim()
const prolog = (el: El) => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${serialize(el)}`
function pivotEntries(root: El): El[] {
  const out: El[] = []
  walk(root, (e, p) => { if (local(e.name) === 'pivotTable' && p && local(p.name) === 'pivotTables') out.push(e) })
  return out
}

/** One sheet of the workbook being written, with what the file had for it (or for its original). */
export class SheetKeeper {
  readonly raw: PreservedSheet | undefined
  readonly ctx: PartContext
  /** Relationship ids: file -> new. */
  private ids = new Map<string, string>()
  private linkCount = 0
  private liveRules = new Set<string>()
  private ruleRanges = new Map<string, string>()

  constructor(private k: Keeper, readonly sheet: Sheet, readonly origin: { id: string; copy: boolean }, readonly adj: Adjuster) {
    this.raw = k.kept.sheets.get(origin.id)
    this.ctx = { sheetId: sheet.id, adj, copy: origin.copy }
  }

  // ---- conditional formats --------------------------------------------------------------------------

  /** The file's version of a conditional format; undefined when ours says it all. */
  conditionalFormat(cf: ConditionalFormat, generated: () => string): string | undefined {
    const e = this.raw?.cf.find((x) => x.id === cf.id)
    if (!e || !cf.ranges.length) return undefined
    const raw = parseEl(e.xml), was = JSON.parse(e.was) as ConditionalFormatRule[]
    const sqref = cf.ranges.map(formatRange).join(' ')
    let made: El[] | undefined
    const gen = () => (made ??= kidsNamed(parseEl(generated() || '<conditionalFormatting/>'), 'cfRule'))
    const same = was.length === cf.rules.length
    const rules = kidsNamed(raw, 'cfRule')
    const first = rules[0]?.attrs
    const renumber = Number(first?.priority) !== cf.priority
    const stop = !!cf.stopIfTrue
    const kids: El[] = []
    const unknown: El[] = []
    rules.forEach((r, i) => {
      const m = e.rules[i]
      const fixed = clone(r)
      if (m < 0 || (same && sameRule(was[m], cf.rules[m]))) {
        let ok = true
        kidsNamed(fixed, 'formula').forEach((f, j) => {
          const old = textOf(f)
          const w = m >= 0 ? formulasOf(was[m])[j] : undefined, n = m >= 0 ? formulasOf(cf.rules[m])[j] : undefined
          const next = w !== undefined && n !== undefined ? (w === n ? old : ruleFormulaToFile(n)) : this.adj.formula(old)
          if (next.includes('#REF!') && !old.includes('#REF!') && w === undefined) ok = false
          setText(f, next)
        })
        // Values of colour scales, data bars and icon sets can be formulas too.
        walk(fixed, (x) => { if (local(x.name) === 'cfvo' && attr(x, 'type') === 'formula') setAttr(x, 'val', this.adj.formula(attr(x, 'val') ?? '')) })
        if (ok) {
          this.k.fixDxfs(fixed)
          if (i === 0 || stop !== (first?.stopIfTrue === '1' || first?.stopIfTrue === 'true')) setAttr(fixed, 'stopIfTrue', stop ? 1 : undefined)
          if (renumber) setAttr(fixed, 'priority', cf.priority + i)
          walk(fixed, (x) => { if (local(x.name) === 'id' && x.name.includes(':')) { this.liveRules.add(textOf(x)); this.ruleRanges.set(textOf(x), sqref) } })
          ;(m < 0 && !same ? unknown : kids).push(fixed)
          return
        }
      }
      const now = same && m >= 0 ? gen()[m] : undefined
      if (now) kids.push(now)
    })
    const all = same ? kids : [...gen(), ...unknown]
    if (!all.length) return ''
    return serialize({ name: 'conditionalFormatting', attrs: { ...raw.attrs, sqref }, kids: all })
  }

  // ---- tables ---------------------------------------------------------------------------------------

  /** Merge the file's table part into ours; returns the XML and the part's own relationships. */
  async table(id: string, generated: string, taken: Set<number>, part: string): Promise<{ xml: string; rels: OutRel[] }> {
    // By id alone: a table can have been moved to another sheet. Copies have ids of their own.
    const e = [...this.k.kept.sheets.values()].flatMap((s) => s.tables).find((t) => t.id === id)
    const number = (table: El) => this.k.tableNumbers.set(id, { id: Number(attr(table, 'id')), columns: kidsNamed(kid(table, 'tableColumns'), 'tableColumn').map((c) => Number(attr(c, 'id'))) })
    if (!e) {
      const xml = generated.replace(/(<table\b[^>]*?\bid=")\d+"/, (_m, a: string) => `${a}${this.k.tableId(undefined, taken)}"`)
      if (this.k.slicers) number(parseEl(xml))
      return { xml, rels: [] }
    }
    const raw = this.moved(parseEl(e.xml)), was = this.moved(parseEl(e.was)), now = parseEl(generated)
    const cols = (t: El) => kidsNamed(kid(t, 'tableColumns'), 'tableColumn')
    const place = pairColumns(cols(was).map((c) => c.attrs.name), cols(now).map((c) => c.attrs.name))
    const key = new Map<El, string>()
    for (const t of [raw, was]) cols(t).forEach((c, i) => key.set(c, String(i)))
    cols(now).forEach((c, i) => key.set(c, place[i] < 0 ? `new${i}` : String(place[i])))
    const ids = cols(raw).map((c) => Number(c.attrs.id) || 0)
    let next = Math.max(0, ...ids)
    // Filter criteria count columns within the table: they follow their column.
    for (const t of [raw, was]) moveFilterColumns(kid(t, 'autoFilter'), (i) => (place.includes(i) ? place.indexOf(i) : undefined))
    const merged = merge3(raw, was, now, { ...FILTER_MERGE, key: (c) => (local(c.name) === 'tableColumn' ? key.get(c) ?? '' : filterKey(c)) })
    const list = kid(merged, 'tableColumns')
    if (list) {
      const mergedCols = cols(now).map((c) => {
        const at = key.get(c)!, r = at.startsWith('new') ? undefined : cols(raw)[Number(at)], w = at.startsWith('new') ? undefined : cols(was)[Number(at)]
        const out = r && w ? merge3(r, w, c) : clone(c)
        setAttr(out, 'id', r ? Number(r.attrs.id) : ++next)
        return out
      })
      list.kids = mergedCols
      if (attr(merged, 'tableType') === 'queryTable' && cols(raw).some((c) => c.attrs.queryTableFieldId !== undefined)) {
        let field = Math.max(0, ...cols(raw).map((c) => Number(c.attrs.queryTableFieldId) || 0))
        for (const c of mergedCols) if (c.attrs.queryTableFieldId === undefined) { setAttr(c, 'uniqueName', c.attrs.id); setAttr(c, 'queryTableFieldId', ++field) }
      }
      setAttr(list, 'count', mergedCols.length)
    }
    // The filter inside the table follows the table's own range.
    const ref = attr(now, 'ref')!
    setAttr(merged, 'ref', ref)
    const filter = kid(merged, 'autoFilter'), nowFilter = kid(now, 'autoFilter')
    if (filter && nowFilter) setAttr(filter, 'ref', attr(nowFilter, 'ref'))
    sortFilterColumns(filter)
    setAttr(merged, 'id', this.k.tableId(Number(attr(raw, 'id')) || undefined, taken))
    this.k.fixDxfs(merged)
    number(merged)
    const rels: OutRel[] = []
    for (const r of e.rels) { const o = await this.k.out.relate(r, r.id, part, { ...this.ctx, table: merged }); if (o) rels.push(o) }
    return { xml: prolog(merged), rels }
  }

  // ---- references in worksheet XML --------------------------------------------------------------------

  private moved(el: El): El {
    if (this.adj.idle) return el
    const c = clone(el)
    this.adjust(c)
    return c
  }

  /** Move every reference below `el`; elements whose cells are gone are taken out. False: `el` itself is gone. */
  private adjust(el: El): boolean {
    if (this.adj.idle) return true
    const { adj } = this
    const visit = (e: El): boolean => {
      const tag = local(e.name)
      const onSheet = attr(e, 'sheet')
      for (const a of ['ref', 'sqref']) {
        const v = attr(e, a)
        if (v === undefined) continue
        if (onSheet !== undefined && tag === 'dataRef') continue
        const next = adj.sqref(v)
        if (next === null) { if (tag !== 'selection') return false; delete e.attrs[a]; continue }
        setAttr(e, a, next)
      }
      for (const a of ['topLeftCell', 'activeCell']) { const v = attr(e, a); if (v !== undefined) setAttr(e, a, adj.ref(v) ?? undefined) }
      if (tag === 'selection' && (e.attrs.activeCell === undefined || e.attrs.sqref === undefined)) { delete e.attrs.activeCell; delete e.attrs.sqref; delete e.attrs.activeCellId }
      if (tag === 'inputCells' || tag === 'cellWatch') { const next = adj.ref(attr(e, 'r') ?? ''); if (next === null) return false; setAttr(e, 'r', next) }
      for (const a of ['linkedCell', 'listFillRange']) { const v = attr(e, a); if (v) setAttr(e, a, adj.formula(v)) }
      if ((tag === 'f' || tag === 'formula' || tag === 'formula1' || tag === 'formula2') && !elementsOf(e).length) setText(e, adj.formula(textOf(e)))
      if (tag === 'sqref' && !elementsOf(e).length) { const next = adj.sqref(textOf(e)); if (next === null) return false; setText(e, next) }
      if (tag === 'from' || tag === 'to') { this.moveCorner(e, tag === 'to'); return true }
      const before = elementsOf(e).length
      e.kids = e.kids.filter((x) => !isEl(x) || visit(x))
      const left = elementsOf(e).length
      // A condition without its range, a list without entries (Excel takes neither).
      if (before && !left) return false
      if (left < before) {
        if (e.attrs.count !== undefined) setAttr(e, 'count', left)
        if (tag === 'scenarios') { delete e.attrs.current; delete e.attrs.show }
      }
      return !(tag === 'conditionalFormatting' && !kid(e, 'sqref') && e.attrs.sqref === undefined)
    }
    return visit(el)
  }

  /** <from>/<to> of an anchor. */
  private moveCorner(e: El, end: boolean): void {
    for (const c of elementsOf(e)) {
      const axis = local(c.name)
      if (axis === 'row' || axis === 'col') setText(c, String(this.adj.line(axis, Number(textOf(c)) || 0, end)))
    }
  }

  // ---- worksheet part ---------------------------------------------------------------------------------

  /** Merge the finished worksheet XML (cells stand in as <sheetData/>) with the file's. */
  async worksheet(xml: string, rels: OutRel[], part: string): Promise<string> {
    const { open, kids } = sliceKids(xml)
    const raw = this.raw
    const selected = (x: string) => {
      const el = parseEl(x)
      if (this.k.wb.props.windows) putViews(el, this.sheet, this.k.wb.props.windows)
      for (const v of elementsOf(el)) setAttr(v, 'tabSelected', this.k.activeSheet(Number(attr(v, 'workbookViewId') ?? 0)) === this.sheet.id ? 1 : undefined)
      return serialize(el)
    }
    rels.push(...this.controls.map((c) => c.rel))
    const controls = this.controls.length ? this.controls.map((c) => c.entry).join('') : undefined
    const list = (inner: string) => `<mc:AlternateContent${Object.entries(CONTROL_NS).map(([p, uri]) => ` xmlns:${p}="${uri}"`).join('')}><mc:Choice Requires="x14"><controls>${inner}</controls></mc:Choice></mc:AlternateContent>`
    const rank = (t: string) => { const i = SHEET_ORDER.indexOf(t); return i < 0 ? SHEET_ORDER.length - 1.5 : i }
    if (!raw) {
      const all = kids.map((k) => ({ tag: k.tag, xml: k.tag === 'sheetViews' ? selected(k.xml) : k.xml }))
      if (controls) { const at = all.findIndex((k) => rank(k.tag) > rank('controls')); all.splice(at < 0 ? all.length : at, 0, { tag: 'controls', xml: list(controls) }) }
      const ext = this.k.slicers?.rest(this.sheet.id, part, rels) ?? [], had = all.find((k) => k.tag === 'extLst')
      if (had && ext.length) had.xml = `<extLst>${inExtOrder([...sliceKids(had.xml).kids.map((k) => k.xml), ...ext], extUri).join('')}</extLst>`
      else if (ext.length) all.push({ tag: 'extLst', xml: `<extLst>${ext.join('')}</extLst>` })
      const views = this.k.sheetViews(this.sheet)
      if (views) { const at = all.findIndex((k) => rank(k.tag) > rank('customSheetViews')); all.splice(at < 0 ? all.length : at, 0, { tag: 'customSheetViews', xml: `<customSheetViews>${views}</customSheetViews>` }) }
      return `${HEAD}${startTag({ xmlns: MAIN, ...open.attrs })}${all.map((k) => k.xml).join('')}</worksheet>`
    }
    const prefixes = new Set(['r', ...Object.entries(raw.root).filter(([, v]) => v === REL.office).map(([k]) => k.slice(6))])
    const out = kids.filter((k) => !MERGED_SHEET_ELEMENTS.has(k.tag) && k.tag !== 'extLst')
    const texts = [...raw.merge.map((m) => m.raw), ...raw.opaque.map((o) => o.xml), ...raw.ext.map((x) => x.xml)].join('\n')
    const named = new Set(raw.rels.filter((r) => texts.includes(`"${r.id}"`)).map((r) => r.id))
    const link = async (r: PreservedRel) => {
      const o = await this.k.out.relate(r, `rIdKept${++this.linkCount}`, part, this.ctx)
      if (o) { rels.push(o); this.ids.set(r.id, o.id) }
    }
    // Relationships nothing in the XML names (PivotTables, comment threads) simply belong to the sheet.
    for (const r of raw.rels) if (!named.has(r.id)) await link(r)
    const linked = async (el: El): Promise<boolean> => {
      const text = serialize(el)
      for (const r of raw.rels) if (named.has(r.id) && !this.ids.has(r.id) && text.includes(`"${r.id}"`)) await link(r)
      return this.k.linkIds(el, this.ids, prefixes)
    }
    for (const tag of MERGED_SHEET_ELEMENTS) {
      const now = kids.find((k) => k.tag === tag), m = raw.merge.find((x) => x.tag === tag)
      if (!m) { if (now) out.push({ tag, xml: tag === 'sheetViews' ? selected(now.xml) : now.xml }); continue }
      const el = this.mergeElement(tag, m, now?.xml)
      if (!el) continue
      if (tag === 'sheetPr' && this.origin.copy) delete el.attrs.codeName
      this.k.fixDxfs(el)
      for (const a of Object.keys(el.attrs)) if (a.includes(':') && prefixes.has(a.split(':')[0])) { await linked(el); if (!this.ids.has(m.raw.match(/:id="([^"]*)"/)?.[1] ?? '')) delete el.attrs[a]; break }
      out.push({ tag, xml: tag === 'sheetViews' ? selected(serialize(el)) : serialize(el) })
    }
    let listed = false
    for (const o of raw.opaque) {
      if (this.origin.copy && o.tag === 'customSheetViews') continue // views are identified by GUID
      const el = parseEl(o.xml)
      if (o.tag === 'customSheetViews') { el.kids = elementsOf(el).filter((v) => !this.k.staleView(v, this.sheet.id)); this.k.fixDxfs(el); if (!el.kids.length) continue }
      if (!this.adjust(el)) continue
      if (o.tag === 'phoneticPr') setAttr(el, 'fontId', 0)
      if (this.k.dropsMacros) walk(el, (e) => { delete e.attrs.macro })
      if (this.origin.copy) walk(el, (e) => { if (/^(control|oleObject)$/.test(local(e.name)) && e.attrs.shapeId) setAttr(e, 'shapeId', this.legacyId(Number(e.attrs.shapeId))) })
      if (!(await linked(el))) continue
      const tag = o.tag === 'AlternateContent' ? local(elementsOf(elementsOf(el)[0])[0]?.name ?? '') : o.tag
      if (tag === 'controls' && controls) {
        // Controls that are only kept (ActiveX) stand in the same list as ours.
        walk(el, (e) => { if (local(e.name) === 'controls') e.kids.push(...elementsOf(parseEl(list(controls)))[0].kids.filter(isEl).flatMap((k) => k.kids)) })
        listed = true
      }
      out.push({ tag, xml: serialize(el) })
    }
    const views = this.k.sheetViews(this.sheet), hadViews = out.find((k) => k.tag === 'customSheetViews')
    if (views && hadViews) hadViews.xml = hadViews.xml.replace(/<\/[^>]*>$/, (end) => views + end)
    else if (views) out.push({ tag: 'customSheetViews', xml: `<customSheetViews>${views}</customSheetViews>` })
    if (controls && !listed) out.push({ tag: 'controls', xml: list(controls) })
    const ext: string[] = []
    for (const x of raw.ext) {
      const uri = x.uri.toUpperCase()
      if (this.origin.copy && SLICER_EXT.has(uri)) continue
      const el = parseEl(x.xml)
      this.k.slicers?.enter(uri)
      if (uri === X14_CF) { this.extendedFormats(el); if (!elementsOf(elementsOf(el)[0]).length) continue }
      if (!this.adjust(el) || !(await linked(el)) || !elementsOf(el).length) continue
      ext.push(serialize(el))
    }
    const own = kids.find((k) => k.tag === 'extLst')
    if (own) ext.push(...sliceKids(own.xml).kids.map((k) => k.xml))
    ext.push(...(this.k.slicers?.rest(this.sheet.id, part, rels) ?? []))
    if (ext.length) out.push({ tag: 'extLst', xml: `<extLst>${inExtOrder(ext, extUri).join('')}</extLst>` })
    const sorted = out.map((k, i) => ({ k, i })).sort((a, b) => rank(a.k.tag) - rank(b.k.tag) || a.i - b.i)
    return `${HEAD}${startTag({ xmlns: MAIN, ...raw.root, ...open.attrs })}${sorted.map((s) => s.k.xml).join('')}</worksheet>`
  }

  private mergeElement(tag: string, m: PreservedSheet['merge'][number], nowXml: string | undefined): El | undefined {
    const [raw, was] = [m.raw, m.was].map((xml) => {
      if (!xml) return undefined
      const el = parseEl(xml), range = tag === 'autoFilter' && !this.adj.idle ? parseRange(attr(el, 'ref') ?? '') : null
      const c0 = range ? this.adj.area(range)?.start.col : undefined
      if (range && c0 !== undefined) moveFilterColumns(el, (i) => {
        const at = { row: range.start.row, col: range.start.col + i }, next = this.adj.area({ start: at, end: at })
        return next ? next.start.col - c0 : undefined
      })
      return this.moved(el)
    })
    const now = nowXml ? parseEl(nowXml) : undefined
    if (raw && !was && !now) return raw
    if (!now) return undefined
    if (!raw) return was && serialize(was) === serialize(now) ? undefined : now
    if (!was) return now
    if (tag === 'sheetViews') {
      const [r, w, n] = [raw, was, now].map((e) => elementsOf(e)[0])
      delete n.attrs.tabSelected
      delete w.attrs.tabSelected
      const pane = (v: El) => { const p = kid(v, 'pane'); return p ? `${p.attrs.xSplit ?? 0},${p.attrs.ySplit ?? 0}` : '' }
      // New panes: the file's selections and scroll positions belong to the old ones.
      if (pane(w) !== pane(n)) r.kids = [...elementsOf(n), ...elementsOf(r).filter((k) => !['pane', 'selection'].includes(local(k.name)))]
      else { w.kids = []; n.kids = [] }
      const view = merge3(r, w, { ...n, kids: [] })
      view.kids = r.kids
      setAttr(view, 'workbookViewId', 0)
      // The sheet in the file's other windows stays as it was there.
      const seen = new Set(['0'])
      const others = elementsOf(raw).slice(1).filter((v) => { const id = attr(v, 'workbookViewId') ?? '0'; return Number(id) <= this.k.windows && !seen.has(id) && !!seen.add(id) })
      return { ...raw, kids: [view, ...others] }
    }
    const merged = merge3(raw, was, now, { ...FILTER_MERGE, key: filterKey })
    if (tag === 'autoFilter') sortFilterColumns(merged)
    return merged
  }

  /** x14 conditional formats: the half of a rule that needs newer Excel follows its main half. */
  private extendedFormats(ext: El): void {
    const linkedOnce = new Set([...(this.raw?.cf ?? [])].flatMap((c) => [...c.xml.matchAll(/<[\w.-]+:id>([^<]*)</g)].map((m) => m[1])))
    for (const list of elementsOf(ext)) list.kids = elementsOf(list).filter((cf) => {
      cf.kids = cf.kids.filter((r) => !isEl(r) || local(r.name) !== 'cfRule' || !linkedOnce.has(attr(r, 'id') ?? '') || this.liveRules.has(attr(r, 'id') ?? ''))
      return !!kidsNamed(cf, 'cfRule').length
    })
  }

  // ---- drawing ----------------------------------------------------------------------------------------

  get hasDrawing(): boolean { return !!this.raw?.drawing }

  /**
   * The sheet's drawing: every object of the model in stacking order, what the file said about each
   * merged in. `pictures.write` stores a bitmap and returns its part name.
   */
  async drawing(part: string, pictures: { writable(src: string): boolean; write(im: { src: string }): string }, chartNumber: () => number): Promise<Map<string, { nativeName: string; nativeHash: string }> | null> {
    const d = this.raw?.drawing ?? { root: {} as Record<string, string>, objects: [] as PreservedObject[], frames: [] as PreservedFrame[], rels: [] as PreservedRel[] }, { wb } = this.k
    const rels: OutRel[] = [], ids = new Map<string, string>(), charts = new Map<string, { nativeName: string; nativeHash: string }>()
    const prefixes = new Set(['r', ...Object.entries(d.root).filter(([, v]) => v === REL.office).map(([k]) => k.slice(6))])
    const props = this.sheet.props, axes = sheetAxes(this.sheet), nodes = objectTree(props)
    const rawOf = new Map(d.objects.map((o) => [o.id, o])), frames = new Map(d.frames.map((f) => [f.id, f]))
    // Numbers of the objects: those of the file stay, for connectors and animations refer to them.
    const fileIds = new Map<string, number>(), usedIds = new Set<number>(), usedNames = new Set<string>()
    const rawEl = new Map<string, El>()
    for (const o of d.objects) if (o.xml) {
      const el = parseEl(this.legacyIds(o.xml))
      if (this.origin.copy) walk(el, (e) => { const spid = local(e.name) === 'cNvPr' ? /\bspid="_x0000_s(\d+)"/.exec(serialize(e))?.[1] : undefined; if (spid) setAttr(e, 'id', spid) })
      rawEl.set(o.id, el)
      walk(el, (e) => { if (local(e.name) === 'cNvPr') { usedIds.add(Number(e.attrs.id) || 0); usedNames.add(attr(e, 'name') ?? '') } })
      fileIds.set(o.id, Number(findName(el)?.attrs.id) || 0)
    }
    for (const s of props.shapes ?? []) if (s.kind === 'control') fileIds.set(s.id, this.controlNumber(rawOf.get(s.id)?.control))
    const freeId = (n: number) => { while (usedIds.has(n)) n++; usedIds.add(n); return n }
    const all = flatten(nodes)
    for (const { obj } of all) if (obj.name) usedNames.add(obj.name)
    all.forEach(({ obj }, i) => { if (!fileIds.has(obj.id)) fileIds.set(obj.id, freeId(i + 2)) })
    const freeName = (base: string, n: number) => { while (usedNames.has(`${base} ${n}`)) n++; usedNames.add(`${base} ${n}`); return `${base} ${n}` }

    const link = async (rid: string): Promise<string | undefined> => {
      if (ids.has(rid)) return ids.get(rid)
      const r = d.rels.find((x) => x.id === rid)
      // SmartArt finds its picture by an id inside another part: that one stays.
      const o = r && await this.k.out.relate(r, relKind(r.type) === 'diagramDrawing' ? rid : `rIdKept${rels.length + 1}`, part, this.ctx)
      if (!o) return undefined
      rels.push(o)
      ids.set(rid, o.id)
      return o.id
    }
    const linkAll = async (el: El): Promise<boolean> => {
      const text = serialize(el)
      for (const r of d.rels) if (text.includes(`"${r.id}"`) || (relKind(r.type) === 'diagramDrawing' && /relIds\b/.test(text))) await link(r.id)
      // What the model holds is settled below.
      walk(el, (e) => { for (const v of Object.values(e.attrs)) if (/^(pic|link):/.test(v)) ids.set(v, v) })
      return this.k.linkIds(el, ids, new Set([...prefixes, ...prefixesOf(el, REL.office)]))
    }
    let optionsNow: Record<string, OptionPlace> | undefined
    const options = () => (optionsNow ??= optionPlaces(props, axes))
    const bitmaps = new Map<string, string>(), targets = new Map<string, string>()
    const bitmap = (src: string): string => {
      let id = bitmaps.get(src)
      if (!id) { bitmaps.set(src, (id = `rIdPicture${bitmaps.size + 1}`)); rels.push({ id, type: REL.image, target: pictures.write({ src }) }) }
      return id
    }
    /** Relationships of what the model holds: bitmaps and links stand in the XML as what they are. */
    const fills: string[] = []
    const picture = (src: string) => (pictures.writable(src) ? String(fills.includes(src) ? fills.indexOf(src) : fills.push(src) - 1) : undefined)
    const settle = (el: El, own?: string): void => {
      walk(el, (e) => {
        for (const k of Object.keys(e.attrs)) {
          if (!k.includes(':')) continue
          const v = attr(e, k)!
          if (v.startsWith('pic:')) e.attrs[k] = v === 'pic:' ? bitmap(own ?? '') : bitmap(fills[Number(v.slice(4))])
          else if (v.startsWith('link:')) {
            const target = v.slice(5)
            if (!targets.has(target)) { const id = `rIdLink${targets.size + 1}`; targets.set(target, id); rels.push({ id, type: `${REL.office}/hyperlink`, target, external: !target.startsWith('#') }) }
            e.attrs[k] = targets.get(target)!
          }
        }
      })
    }

    const make = async (n: ObjectNode, base: { x: number; y: number } | undefined, place: Place): Promise<El | undefined> => {
      const { kind, obj } = n.ref, twin = kind === 'shape' && !rawEl.has(obj.id) ? obj.copyOf : undefined
      const raw = rawOf.get(twin ?? obj.id), had = rawEl.get(twin ?? obj.id)
      const opts: WriteOptions = { id: fileIds.get(obj.id)!, fileId: (id) => fileIds.get(id), base, picture, box: base ? undefined : place, linked: (obj as ShapeDef).textLink ? this.linkedText((obj as ShapeDef).textLink!) : undefined }
      let el: El | undefined
      if (kind === 'image' && !pictures.writable(obj.src)) return undefined
      if (kind === 'shape' && obj.kind === 'slicer' && !(opts.slicer = this.k.slicers?.view(this.sheet.id, obj))) return undefined
      if (kind === 'chart') {
        el = await this.chartObject(obj, had && raw, had, part, { number: chartNumber, name: (n) => obj.name ?? freeName('Chart', n), rels, d: d.rels, charts, opts })
      } else if (had && raw) {
        const was = JSON.parse(raw.was) as ShapeDef | ImageDef, now = JSON.parse(objectKey(obj)) as ShapeDef | ImageDef
        el = clone(had)
        if (kind === 'image') { (was as ImageDef).src = ''; (now as ImageDef).src = '' }
        if (raw.was !== JSON.stringify(JSON.parse(objectKey(obj)))) {
          if (kind === 'shape' && (obj.kind === 'other' || obj.kind === 'slicer')) mergeProps(el, was, now, opts)
          else el = alternates(el, (e) => mergeObject(e, was, now, opts))
        }
        if (twin && !(kind === 'shape' && obj.kind === 'control')) {
          const own = findName(el)
          if (own) { setAttr(own, 'id', String(opts.id)); own.kids = own.kids.filter((k) => !isEl(k) || local(k.name) !== 'extLst') }
        }
        if (opts.slicer) walk(el, (e) => { if (/^(slicer|timeslicer)$/.test(local(e.name)) && e.attrs.name !== undefined) setAttr(e, 'name', encodeXString(opts.slicer!.name)) })
        if (kind === 'shape' && obj.kind === 'other') {
          if (!this.keepsObject(el)) return undefined
          walk(el, (e) => { if (e.attrs.textlink) setAttr(e, 'textlink', this.adj.formula(attr(e, 'textlink')!)) })
        }
      } else if (kind === 'image' || obj.kind !== 'other') {
        el = parseEl(objectXml(obj, { ...opts, fresh: true }, obj.name ?? freeName(...defaultName(n.ref), kind === 'shape' && obj.kind === 'control' ? opts.id & 1023 : opts.id - 1)))
      }
      if (!el) return undefined
      if (kind === 'shape' && obj.kind === 'control') {
        const first = options()[obj.id]?.index === 1, s: ShapeDef = { ...obj, control: { ...obj.control!, first: first || undefined } }, corners = obj.group ? rectToAnchor(place, axes.cols, axes.rows, 1) : cornersNow(obj.anchor, axes)
        this.control(raw?.control, { s: this.k.dropsMacros ? { ...s, macro: undefined } : s, n: opts.id, name: attr(findName(el), 'name') ?? '', corners, box: place, z: this.controls.length + 1, theme: wb.theme.colors })
        walk(el, (e) => { if (local(e.name) === 'compatExt') setAttr(e, 'spid', `_x0000_s${opts.id}`); if (local(e.name) === 'cNvPr') setAttr(e, 'id', String(opts.id)) })
        // The program that knows its number shows it, all others leave it out.
        if (local(el.name) !== 'AlternateContent' && base) el = forA14(el)
      }
      if (kind !== 'chart' && had && !(await linkAll(el))) {
        if (kind === 'shape' && (obj.kind === 'other' || obj.kind === 'group')) {
          this.k.lose('object', `Drawing objects that are damaged in the file: their content is missing there (${obj.kind === 'other' ? obj.other!.what : 'group'})`, this.sheet.name)
          return undefined
        }
        // Something it refers to is missing in the file: as the model has it.
        el = parseEl(objectXml(obj as ShapeDef, { ...opts, fresh: true }, obj.name))
      }
      settle(el, kind === 'image' ? obj.src : undefined)
      if (this.k.dropsMacros) walk(el, (e) => { if (e.attrs.macro) e.attrs.macro = '' })
      if (n.kids.length || (kind === 'shape' && obj.kind === 'group')) {
        const inner = groupBase(el), space = (obj as ShapeDef).space ?? { w: place.w, h: place.h }, members: El[] = []
        for (const k of n.kids) { const m = await make(k, inner, placeInGroup(k.ref.obj, place, space)); if (m) members.push(m) }
        if (!members.length) return undefined
        const at = el.kids.findIndex((k) => isEl(k) && local(k.name) === 'extLst'), kids = el.kids.filter((k) => !isEl(k) || k.name !== 'members')
        kids.splice(at < 0 ? kids.length : at, 0, ...members)
        el.kids = kids
      }
      return el
    }

    const anchors: string[] = []
    for (const n of nodes) {
      const { obj } = n.ref, turn = obj as ShapeDef, f = frames.get(obj.id)
      const place: Place = { ...boxOf(obj, axes), rot: turn.rot ?? 0, flipH: !!turn.flipH, flipV: !!turn.flipV }
      const el = await make(n, undefined, place)
      if (!el) continue
      const control = turn.kind === 'control'
      let root = parseEl(f?.xml ?? frameXml(cornersNow(obj.anchor, axes), obj))
      if (!f && control && local(el.name) !== 'AlternateContent') root = forA14(root)
      if (f) {
        let holder = root
        walk(root, (e, parent) => { if (e.name === 'object' && parent) holder = parent })
        if (f.anchor !== JSON.stringify(obj.anchor) || outgrown(holder, obj.anchor, axes)) { placeAnchor(holder, cornersNow(obj.anchor, axes)); if (!control) alternates(el, (e) => { setBox(e, place); return e }) ; if (turn.kind === 'slicer') setFallback(el, place) }
        const data = kid(holder, 'clientData')
        if (data && f.locked !== (obj.locked !== false)) setAttr(data, 'fLocksWithSheet', obj.locked === false ? 0 : undefined)
        if (data && f.print !== !obj.noPrint) setAttr(data, 'fPrintsWithSheet', obj.noPrint ? 0 : undefined)
      } else if (!control) alternates(el, (e) => { setBox(e, place); return e })
      walk(root, (e) => { e.kids = e.kids.map((k) => (isEl(k) && k.name === 'object' ? el : k)) })
      anchors.push(serialize(root))
    }
    if (!anchors.length) return null
    const root = { 'xmlns:xdr': 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing', 'xmlns:a': 'http://schemas.openxmlformats.org/drawingml/2006/main', 'xmlns:r': REL.office, ...d.root }
    this.k.out.add(part, `${HEAD}<xdr:wsDr${attrText(root)}>${anchors.join('')}</xdr:wsDr>`, CT_DRAWING)
    this.k.out.addRels(part, rels)
    return charts
  }

  /** The frame of a chart, with its part: the file's with the edits in it, or a new one. */
  private async chartObject(def: ChartDef, raw: PreservedObject | undefined, had: El | undefined, part: string, o: { number: () => number; name: (n: number) => string; rels: OutRel[]; d: PreservedRel[]; charts: Map<string, { nativeName: string; nativeHash: string }>; opts: WriteOptions }): Promise<El | undefined> {
    const { wb } = this.k, rel = raw && o.d.find((r) => r.id === raw.rel)
    const xml = rel?.part && await this.k.chart(rel.part, this.ctx, raw!.chart!, def, this.sheet.name)
    const out = xml && await this.k.out.relate(rel!, `rIdKept${o.rels.length + 1}`, part, this.ctx)
    if (out && xml) {
      const el = clone(had!)
      o.rels.push(out)
      mergeProps(el, JSON.parse(raw!.was) as ShapeDef, objectProps(def) as ShapeDef, o.opts)
      walk(el, (e) => { if (local(e.name) === 'chart') for (const k of Object.keys(e.attrs)) if (k.includes(':') && local(k) === 'id') e.attrs[k] = out.id })
      o.charts.set(def.id, { nativeName: attr(findName(el), 'name') ?? '', nativeHash: chartFingerprint(xml) })
      return el
    }
    const n = o.number(), made = chartParts(wb, this.sheet.id, def, n), name = o.name(n), rid = `rIdCellarChart${n}`
    for (const p of made.parts) this.k.out.add(p.name, p.data, p.type)
    o.rels.push({ id: rid, type: made.rel, target: made.target })
    o.charts.set(def.id, { nativeName: name, nativeHash: chartFingerprint(made.xml) })
    const el = parseEl(chartFrameXml(def, o.opts.id, name, rid))
    mergeProps(el, {} as ShapeDef, objectProps(def) as ShapeDef, o.opts)
    setName(el, name)
    return el
  }

  /** What a cell a shape is linked to shows. */
  private linkedText(ref: string): string {
    const { wb } = this.k, at = parseSheetRange(ref), sheet = at?.sheet ? wb.getSheetByName(at.sheet) : this.sheet
    return at && sheet ? formatCellValue(sheet.getValue(at.range.start.row, at.range.start.col), wb.styles.get(sheet.styleIdAt(at.range.start.row, at.range.start.col)).numberFormat).text : ''
  }

  /** Slicer shapes need their slicer; a copied sheet has none. */
  private keepsObject(el: El): boolean {
    let name: string | undefined, slicer = false
    walk(el, (e) => { if (local(e.name) === 'slicer' || local(e.name) === 'timeslicer') { slicer = true; name = attr(e, 'name') ?? name } })
    if (!slicer) return true
    return !this.origin.copy && (name === undefined || !this.k.isDeadSlicer(name))
  }

  // ---- notes and legacy drawing -------------------------------------------------------------------------

  private noteMap?: Map<number, PreservedNote>
  /** What the file said about the note on a cell. */
  private note(key: number): PreservedNote | undefined {
    if (!this.noteMap) {
      this.noteMap = new Map()
      // The same note, edited; not another one in its place.
      const same = (c: Comment, n: PreservedNote) => c.text === n.text || c.author === n.author || noteLookKey(c) === n.look
      const moved: PreservedNote[] = [], isNote = (k: number) => { const c = this.sheet.comments.get(k); return !!c && !isThread(c) }
      for (const n of this.raw?.notes ?? []) {
        const at = this.adj.area({ start: { row: n.row, col: n.col }, end: { row: n.row, col: n.col } })
        const cell = at ? cellKey(at.start.row, at.start.col) : -1
        if (cell >= 0 && isNote(cell) && same(this.sheet.comments.get(cell)!, n)) this.noteMap.set(cell, n)
        else moved.push(n)
      }
      // Sorted or moved elsewhere.
      if (moved.length) {
        const byText = new Map<string, number[]>()
        for (const [k, c] of this.sheet.comments) if (!isThread(c) && !this.noteMap.has(k)) byText.set(c.text, [...(byText.get(c.text) ?? []), k])
        for (const n of moved) { const k = byText.get(n.text)?.shift(); if (k !== undefined) this.noteMap.set(k, n) }
      }
    }
    return this.noteMap.get(key)
  }

  /** <text> of a note as in the file, while it still says the same in the same formatting. */
  noteText(key: number): string | undefined {
    const n = this.note(key), c = this.sheet.comments.get(key)
    return n && c?.text === n.text && JSON.stringify(c.rich) === n.rich ? n.xml : undefined
  }

  /** VML shape of a note as the file had it, on its present cell, with the box and colour of now. */
  noteShape(key: number, shapeId: string, axes: () => Axes): string | undefined {
    const n = this.note(key), c = this.sheet.comments.get(key)
    if (!n?.shape || !c) return undefined
    const { row, col } = keyToAddress(key), dr = row - n.row, dc = col - n.col
    let shape = n.shape
      .replace(/^(<v:\w+\b[^>]*?\bid=)(?:"[^"]*"|'[^']*')/, `$1"${shapeId}"`)
      .replace(/\s+o:spid="[^"]*"/, '')
      .replace(/(<x:Row>)\s*\d+\s*/, `$1${row}`)
      .replace(/(<x:Column>)\s*\d+\s*/, `$1${col}`)
    const was = JSON.parse(n.look) as Pick<Comment, 'box' | 'visible' | 'fill'>
    shape = shape.replace(/(<x:Anchor>)([^<]*)/, (_m, tag: string, v: string) => {
      if (JSON.stringify(was.box) !== JSON.stringify(c.box)) return tag + noteAnchor(c, row, col, axes)
      const a = v.split(',').map((s) => Number(s.trim()))
      return a.length === 8 && a.every(Number.isFinite) ? tag + [Math.max(0, a[0] + dc), a[1], Math.max(0, a[2] + dr), a[3], Math.max(0, a[4] + dc), a[5], Math.max(0, a[6] + dr), a[7]].join(', ') : tag + v
    })
    if (was.visible !== c.visible) {
      shape = shape.replace(/<x:Visible\s*\/>|<x:Visible>[^<]*<\/x:Visible>/g, '').replace(/visibility\s*:\s*\w+/i, `visibility:${c.visible ? 'visible' : 'hidden'}`)
      if (c.visible) shape = shape.replace(/<\/x:ClientData>/, '<x:Visible/></x:ClientData>')
    }
    if (was.fill !== c.fill) shape = shape.replace(/(\bfillcolor\s*=\s*)(?:"[^"]*"|'[^']*')/, `$1"${c.fill ?? 'infoBackground [80]'}"`)
    return shape
  }

  /**
   * Id of a control or embedded object (`1025`), the same in the VML, the worksheet and the drawing.
   * Ids are unique in a workbook, so a copied sheet takes new ones, in number blocks of its own.
   */
  private legacyId(id: number): number {
    if (!this.origin.copy || !this.raw?.vml?.idmaps.includes(id >> 10)) return id
    let block = this.idBlocks.get(id >> 10)
    if (block === undefined) this.idBlocks.set(id >> 10, (block = this.k.nextIdmap()))
    return block * 1024 + (id & 1023)
  }
  private idBlocks = new Map<number, number>()
  private legacyIds(text: string): string {
    return this.origin.copy ? text.replace(/\b_x0000_s(\d+)\b/g, (_m, id: string) => `_x0000_s${this.legacyId(Number(id))}`) : text
  }

  // ---- form controls ------------------------------------------------------------------------------------

  /** What drawing() made of the form controls: the worksheet's part of them and their legacy shapes. */
  private controls: { entry: string; vml: string; rel: OutRel }[] = []
  private controlBlock = 0
  private controlCount = 0
  /** Number of a control: that of the file; new ones and those of a copied sheet count in a block of their own. */
  private controlNumber(raw: RawControl | undefined): number {
    if (raw && !this.origin.copy) return raw.n
    if (!this.controlBlock || this.controlCount > 1000) { this.controlBlock = this.k.nextIdmap(); this.controlCount = 0; this.controlBlocks.push(this.controlBlock) }
    return this.controlBlock * 1024 + ++this.controlCount
  }
  private controlBlocks: number[] = []
  private control(raw: RawControl | undefined, now: ControlNow): void {
    const id = `rIdCellarControl${this.controls.length + 1}`, { entry, prop, vml } = controlParts(raw, now, id), part = this.k.out.free(`xl/ctrlProps/ctrlProp${this.k.nextControl()}.xml`)
    this.k.out.add(part, prop, 'application/vnd.ms-excel.controlproperties+xml')
    this.controls.push({ entry: controlEntry(entry), vml, rel: { id, type: `${REL.office}/ctrlProp`, target: `../${part.slice(3)}` } })
  }

  get hasVml(): boolean { return !!this.raw?.vml?.shapes.length || !!this.controls.length }
  /** Shapes of controls and embedded objects for the sheet's VML drawing, with their relationships. */
  async vml(part: string): Promise<{ root: string; shapes: string; idmaps: number[]; rels: OutRel[] } | undefined> {
    const mine = this.controls.map((c) => c.vml).join(''), v = this.raw?.vml ?? (mine ? { root: VML_ROOT, shapes: [], idmaps: [], rels: [] } : undefined)
    if (!v) return undefined
    const rels: OutRel[] = []
    for (const r of v.rels) { const o = await this.k.out.relate(r, r.id, part, this.ctx); if (o) rels.push(o) }
    const shapes = v.shapes.map((s) => {
      s = this.legacyIds(s)
      if (this.k.dropsMacros) s = s.replace(/<x:FmlaMacro>[\s\S]*?<\/x:FmlaMacro>/g, '')
      if (this.adj.idle) return s
      return s
        .replace(/(<x:(?:FmlaLink|FmlaRange|FmlaTxbx|FmlaGroup|FmlaPict)>)([^<]*)/g, (_m, tag: string, f: string) => tag + escapeXml(this.adj.formula(unescapeXml(f))))
        .replace(/(<x:Anchor>)([^<]*)/, (_m, tag: string, t: string) => {
          const a = t.split(',').map((x) => Number(x.trim()))
          if (a.length !== 8 || !a.every(Number.isFinite)) return tag + t
          return tag + [this.adj.line('col', a[0], false), a[1], this.adj.line('row', a[2], false), a[3], this.adj.line('col', a[4], true), a[5], this.adj.line('row', a[6], true), a[7]].join(', ')
        })
    }).join('')
    return { root: v.root, shapes: (mine && !shapes.includes('id="_x0000_t201"') ? CONTROL_SHAPETYPE : '') + shapes + mine, idmaps: [...new Set([...v.idmaps.map((b) => this.legacyId(b * 1024) >> 10), ...this.controlBlocks])], rels }
  }
}

const CHARTSHEET_ORDER = ['sheetPr', 'sheetViews', 'sheetProtection', 'customSheetViews', 'pageMargins', 'pageSetup', 'headerFooter', 'drawing', 'legacyDrawing', 'legacyDrawingHF', 'drawingHF', 'picture', 'webPublishItems', 'extLst']
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
const startTag = (attrs: Record<string, string>) => `<worksheet${attrText(attrs)}>`

const formulasOf = (r: ConditionalFormatRule): string[] => (r.type === 'cellIs' ? r.values : r.type === 'expression' ? [r.formula] : [])
/** Same rule apart from its formulas (those follow the cells). */
function sameRule(a: ConditionalFormatRule | undefined, b: ConditionalFormatRule | undefined): boolean {
  const key = (r: ConditionalFormatRule | undefined) => JSON.stringify(r && { ...r, values: undefined, formula: undefined })
  return !!a && !!b && key(a) === key(b) && formulasOf(a).length === formulasOf(b).length
}

function findName(el: El): El | undefined {
  let hit: El | undefined
  walk(el, (e) => { if (!hit && local(e.name) === 'cNvPr') hit = e })
  return hit
}

function setName(el: El, name: string): void { const e = findName(el); if (e) setAttr(e, 'name', name) }

/** An element of the drawing only programs that know form controls there look at. */
const forA14 = (el: El): El => ({ name: 'mc:AlternateContent', attrs: { 'xmlns:mc': NS_MC }, kids: [{ name: 'mc:Choice', attrs: { 'xmlns:a14': 'http://schemas.microsoft.com/office/drawing/2010/main', Requires: 'a14' }, kids: [el] }, { name: 'mc:Fallback', attrs: {}, kids: [] }] })
const VML_ROOT = '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">'

/** What a new object without a name is called in the file. */
const defaultName = (r: ObjectRef): [string] => [r.kind === 'image' ? 'Picture' : r.kind === 'chart' ? 'Chart' : r.obj.kind === 'control' ? CONTROL_NAMES[r.obj.control!.type] : r.obj.kind === 'group' ? 'Group' : r.obj.kind === 'line' ? 'Connector' : r.obj.textBox ? 'TextBox' : 'Shape']

/** Every version of an object an element holds (newer programs read the choice, older ones the fallback). */
function alternates(el: El, change: (e: El) => El): El {
  if (local(el.name) !== 'AlternateContent') return change(el)
  const kind = local(elementsOf(elementsOf(el)[0])[0]?.name ?? '')
  for (const branch of elementsOf(el)) branch.kids = branch.kids.map((k) => (isEl(k) && local(k.name) === kind ? change(k) : k))
  return el
}

/** What programs without slicers show in the place of one. */
function setFallback(el: El, box: Place): void {
  const old = elementsOf(el).find((b) => local(b.name) === 'Fallback')
  for (const sp of elementsOf(old)) setBox(sp, box)
}

/** An object that keeps its size, while lines below it got another size or were hidden: its second corner is elsewhere now. */
function outgrown(el: El, a: ObjectAnchor, axes: Axes): boolean {
  if (!a.ext || local(el.name) !== 'twoCellAnchor') return false
  const now = cornersNow(a, axes)
  return (['from', 'to'] as const).some((c) => {
    const e = kid(el, c), n = (t: string) => Number(textOf(kid(e, t))) || 0
    const off = (v: number) => v / 9525
    return Math.abs(axes.cols.offset(n('col')) + off(n('colOff')) - axes.cols.offset(now[c].col) - (now[c].dx ?? 0)) > 2 || Math.abs(axes.rows.offset(n('row')) + off(n('rowOff')) - axes.rows.offset(now[c].row) - (now[c].dy ?? 0)) > 2
  })
}

/** Put an anchor where the object is now. `a` has its corners as they are. */
function placeAnchor(el: El, a: ObjectAnchor): void {
  const p = el.name.includes(':') ? el.name.slice(0, el.name.indexOf(':') + 1) : '', kind = local(el.name)
  const corner = (tag: 'from' | 'to'): El => ({
    name: p + tag, attrs: {},
    kids: ([['col', a[tag].col], ['colOff', Math.round((a[tag].dx ?? 0) * 9525)], ['row', a[tag].row], ['rowOff', Math.round((a[tag].dy ?? 0) * 9525)]] as const).map(([t, v]) => ({ name: p + t, attrs: {}, kids: [String(v)] }))
  })
  const emu = (v: number) => String(Math.round(v * 9525)), rest = elementsOf(el).filter((k) => !['from', 'to', 'pos', 'ext'].includes(local(k.name)))
  const ext = (): El => ({ name: `${p}ext`, attrs: { cx: emu(a.ext!.w), cy: emu(a.ext!.h) }, kids: [] })
  if (kind === 'oneCellAnchor' && a.ext && !a.at) { el.kids = [corner('from'), ext(), ...rest]; return }
  if (kind === 'absoluteAnchor' && a.ext && a.at) { el.kids = [{ name: `${p}pos`, attrs: { x: emu(a.at.x), y: emu(a.at.y) }, kids: [] }, ext(), ...rest]; return }
  if (kind !== 'twoCellAnchor') { el.name = `${p}twoCellAnchor`; el.attrs = {} }
  if (a.ext) el.attrs.editAs = a.at ? 'absolute' : 'oneCell'
  else if (el.attrs.editAs !== 'twoCell') delete el.attrs.editAs
  el.kids = [corner('from'), corner('to'), ...rest]
}
