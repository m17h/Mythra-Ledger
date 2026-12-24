/**
 * Puts the PivotTables of the model into the package leanPackage.ts writes: one pivotTable part per
 * definition, one cache per group of definitions that share their data.
 *
 * What came from the opened file and was not changed goes back as the file had it (moved along with
 * its cells). As soon as one PivotTable of a cache was changed, the cache and that PivotTable are
 * written anew, with everything of the old parts the model has no field for.
 */
import type { RangeAddress } from '../../model/address'
import { rangesIntersect } from '../../model/address'
import type { Workbook } from '../../model/workbook'
import type { CellValue } from '../../model/types'
import { computeReport, isModern } from '../../pivot/compute'
import { sameName, visibleItems, type PivotSource } from '../../pivot/fields'
import { pivotAreas } from '../../pivot/getPivotData'
import { knownSource, missingFields, sourceNames } from '../../pivot/kept'
import { rememberedItems } from '../../slicers/deleted'
import { readPivotSource, resolvePivotSource } from '../../pivot/source'
import type { PivotDef } from '../../pivot/types'
import type { SlicerCache } from '../../slicers/types'
import { escapeXml } from '../ooxml'
import { relativeTarget, relsXml, type OutPart, type OutRel, type PartWriter } from '../preserve/parts'
import { relKind } from '../preserve/claims'
import type { Keeper } from '../preserve/save'
import type { PreservedLoss } from '../preserve/types'
import { attr, elementsOf, kid, kidsNamed, local, parseEl, serialize, setAttr, walk, type El } from '../preserve/xml'
import { pivotHash } from './hash'
import { cachedSource, readCache, type CacheInfo } from './cache'
import { EXT, PART_TYPES } from './xml'
import { cacheDefinitionXml, cacheModel, cacheRecordsXml, HEAD, text, type CacheModel } from './writeCache'
import { alignRaw, movedTableXml, pivotTableXml } from './writeTable'

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
/** The number slicers and timelines know a cache by. */
const SLICER_ID = /<(?:[\w.-]+:)?pivotCacheDefinition\b[^>]*?\bpivotCacheId="(\d+)"/

export interface PivotSaveOptions {
  format: (code: string | undefined) => number
  keep: Keeper | null
  losses?: PreservedLoss[]
}

interface Entry { sheetId: string; def: PivotDef; raw: boolean }
interface CacheGroup { part?: string; entries: Entry[] }
/** One cache of the file as slicers see it. `columns`: its fields as they were written; absent: the cache is the file's own. */
interface SlicedCache { slicerId?: string; columns?: { name: string; items: { label: string; calc: boolean }[]; gone: Set<number>; hidden: Set<number> | null }[] }

export class PivotBook {
  readonly parts: OutPart[] = []
  /** Marks for the sidecar: which definitions stand in the file as real PivotTables, and how. */
  readonly written = new Map<string, string>()
  private rels = new Map<string, OutRel[]>()
  private caches: { cacheId: number; id: string; name: string }[] = []
  private used: Set<number>
  /** cacheId per cache part of the opened file. */
  private oldIds = new Map<string, number>()
  private count = { table: 0, cache: 0 }
  /** Where the PivotTables stand that are in the file, for the slicers connected to them. */
  private places = new Map<string, { group: SlicedCache; name: string; sheetId: string; sheet: string }>()
  private slicerIds = new Set<number>()

  private constructor(private wb: Workbook, private o: PivotSaveOptions) {
    const book = wb.preserved?.book
    const el = book?.elements.find((e) => e.tag === 'pivotCaches')
    for (const c of el ? elementsOf(parseEl(el.xml)) : []) {
      const rel = book!.rels.find((r) => Object.entries(c.attrs).some(([k, v]) => /:id$/.test(k) && v === r.id))
      if (rel?.part) this.oldIds.set(rel.part, Number(attr(c, 'cacheId')))
    }
    this.used = new Set(this.oldIds.values())
  }

  static async create(wb: Workbook, o: PivotSaveOptions): Promise<PivotBook> {
    const b = new PivotBook(wb, o)
    if (wb.props.slicers?.length && !o.losses) for (const part of b.oldIds.keys()) { const id = SLICER_ID.exec((await o.keep?.out.text(part)) ?? '')?.[1]; if (id) b.slicerIds.add(Number(id)) }
    for (const g of b.groups()) await b.group(g)
    return b
  }

  sheetRels(sheetId: string): OutRel[] { return this.rels.get(sheetId) ?? [] }
  bookRels(): OutRel[] { return this.caches.map((c) => ({ id: c.id, type: `${REL}/pivotCacheDefinition`, target: relativeTarget('xl/workbook.xml', c.name) })) }
  place(id: string) { return this.places.get(id) }
  /** The items of a field of the cache of a PivotTable; undefined when the file's own parts were written. */
  items(id: string, field: string) { return this.places.get(id)?.group.columns?.find((c) => sameName(c.name, field)) }
  /** Children of <pivotCaches>. */
  bookEntries(): string { return this.caches.map((c) => `<pivotCache cacheId="${c.cacheId}" r:id="${c.id}"/>`).join('') }

  private lose(message: string, sheet: string): void {
    const l = this.o.losses?.find((x) => x.message === message)
    if (l) { l.count = (l.count ?? 1) + 1; if (!l.sheets?.includes(sheet)) (l.sheets ??= []).push(sheet) } else this.o.losses?.push({ kind: 'pivot', message, count: 1, sheets: [sheet] })
  }

  /** A slicer was connected to it here: the file has neither its items nor the number slicers know the cache by. */
  private newlySliced(def: PivotDef): boolean {
    const known = this.wb.preserved?.slicers?.caches
    return (this.wb.props.slicers ?? []).some((c) => c.pivots?.includes(def.id) && !(JSON.parse(known?.get(c.native?.part ?? '') ?? '{}') as SlicerCache).pivots?.includes(def.id))
  }
  private slicerId(rows: number): string {
    let id = 1e9 + (rows % 1e8)
    while (this.slicerIds.has(id)) id++
    this.slicerIds.add(id)
    return String(id)
  }

  private groups(): CacheGroup[] {
    const { wb } = this
    const out = new Map<string, CacheGroup>()
    for (const sheet of wb.sheets) {
      for (const def of sheet.props.pivots ?? []) {
        const native = def.native && wb.preserved?.parts.has(def.native.part) ? def.native : undefined
        if (!def.output) continue // its cells were deleted, and the PivotTable with them
        const raw = !!native && !native.edited && !this.newlySliced(def)
        const src = def.source
        const part = def.cache && wb.preserved?.parts.has(def.cache) ? def.cache : undefined
        const key = part ?? def.cache ?? JSON.stringify([src.table ?? src.name ?? [src.sheetId, src.range], def.groups ?? [], def.calcFields ?? [], def.calcItems ?? []])
        const g = out.get(key) ?? { part, entries: [] }
        g.entries.push({ sheetId: sheet.id, def, raw })
        out.set(key, g)
      }
    }
    // A PivotTable we cannot recompute keeps the cache of the file; changed ones get their own then.
    return [...out.values()].flatMap((g) => {
      if (!g.part || g.entries.every((e) => e.raw) || !g.entries.some((e) => e.def.readOnly)) return [g]
      return [{ part: g.part, entries: g.entries.filter((e) => e.raw) }, { entries: g.entries.filter((e) => !e.raw).map((e) => ({ ...e, def: { ...e.def, cache: undefined } })) }]
    })
  }

  private async group(g: CacheGroup): Promise<void> {
    const { wb, o } = this
    const check = !!o.losses
    const rawXml = g.part && o.keep ? await o.keep.out.text(g.part) : undefined
    const src = g.entries[0].def.source
    const sliced: SlicedCache = {}
    const place = (e: Entry) => this.places.set(e.def.id, { group: sliced, name: e.def.name, sheetId: e.sheetId, sheet: wb.getSheet(e.sheetId)!.name })
    if (rawXml !== undefined && g.entries.every((e) => e.raw)) {
      // As it was. Its records are written as they are.
      const cache = this.addCache(this.oldIds.get(g.part!))
      g.entries.forEach(place)
      if (check) return
      sliced.slicerId = SLICER_ID.exec(rawXml)?.[1]
      const xml = moveSource(rawXml, src, wb)
      const rels: OutRel[] = []
      for (const r of wb.preserved!.parts.get(g.part!)!.rels) { const out = await o.keep!.out.relate(r, r.id, cache.name, { sheetId: '', adj: o.keep!.bookAdjuster(), copy: false }); if (out) rels.push(out) }
      this.add(cache.name, xml, PART_TYPES.cache, rels)
      for (const e of g.entries) await this.rawTable(e, cache, xml)
      return
    }
    const raw = rawXml === undefined ? undefined : readCache(rawXml)
    if (check) {
      const have = await sourceOf(wb, o.keep?.out, g.entries.map((e) => e.def), g.part, raw, 'headers')
      for (const e of g.entries) if (have && !missingFields(e.def, have.data).length) place(e); else this.lose('PivotTables whose source data is gone (their values stay; choose their data again with PivotTable Analyze > Change Data Source)', wb.getSheet(e.sheetId)!.name)
      return
    }
    const found = await sourceOf(wb, o.keep?.out, g.entries.map((e) => e.def), g.part, raw)
    if (!found) return
    const { data: source } = found
    let model: CacheModel
    try {
      model = cacheModel(g.entries[0].def, source, raw, rememberedItems(this.wb, g.entries.map((e) => e.def.id)))
    } catch (e) {
      console.warn('A PivotTable was saved as values only:', e)
      return
    }
    // Items are listed for every field a report, slicer or group points at.
    const listed = new Set<number>()
    const list = (name: string) => { const i = model.indexOf(name); if (i >= 0) listed.add(i) }
    const slicers = new Set<number>()
    const mine = (wb.props.slicers ?? []).filter((c) => c.pivots?.some((id) => g.entries.some((e) => e.def.id === id))).map((c) => c.field!)
    for (const name of [...(g.part ? (o.keep?.slicerFields(g.part) ?? []) : []), ...mine]) { const i = model.indexOf(name); if (i >= 0) { listed.add(i); slicers.add(i) } }
    for (const { def } of g.entries) for (const f of [...def.rows, ...def.cols, ...def.filters, ...(def.offReport ?? [])]) list(f.field)
    for (const c of model.columns) if (c.group) list(c.group.base)
    const reports = g.entries.map((e) => {
      try {
        const r = computeReport(e.def, source)
        // A refresh in Excel would take the renamed or deleted columns off the report.
        const stale = this.isStale(e, r.result.cells) && !(found.old && this.fits(e, r.result.rows, r.result.cols))
        return { e, ...r, stale }
      } catch (err) {
        console.warn(`${e.def.name} was saved as values only:`, err)
        return null
      }
    }).filter((x) => !!x)
    if (!reports.length) return
    const slicerId = raw?.slicerId ?? (slicers.size ? this.slicerId(model.source.rows.length) : undefined)
    const cache = this.addCache(g.part ? this.oldIds.get(g.part) : undefined)
    const opt = g.entries.map((e) => e.def.options ?? {})
    const records = !opt.some((x) => x.saveData === false)
    const xml = cacheDefinitionXml(model, g.entries[0].def, {
      source: `<worksheetSource${Object.entries(found.source).map(([k, v]) => ` ${k}="${text(v)}"`).join('')}/>`, listed, format: o.format, raw, slicerId, records,
      refreshOnLoad: !records || reports.some((r) => r.stale) || opt.some((x) => x.refreshOnOpen),
      author: raw ? (attr(raw.el, 'refreshedBy') ?? 'Mythra Ledger') : (wb.props.author || 'Mythra Ledger')
    })
    const rels: OutRel[] = []
    if (records) {
      const name = this.name(`xl/pivotCache/pivotCacheRecords`, this.count.cache)
      this.add(name, cacheRecordsXml(model, listed), PART_TYPES.records)
      rels.push({ id: 'rId1', type: `${REL}/pivotCacheRecords`, target: relativeTarget(cache.name, name) })
    }
    this.add(cache.name, xml, PART_TYPES.cache, rels)
    for (const { e, result, detail, stale } of reports) {
      const { def } = e
      let old: El | undefined
      if (def.native && raw && o.keep) {
        old = parseEl(await o.keep.out.text(def.native.part))
        o.keep.fixDxfs(old)
        if (def.native.copy) delete old.attrs['xr:uid']
        alignRaw(old, raw.fields.map((f) => f.name), model.columns)
      }
      const body = pivotAreas(def)[0]
      const filterRows = result.report.filterRows
      const area: RangeAddress = stale ? body : { start: { row: def.location.row + filterRows, col: def.location.col }, end: { row: def.location.row + result.rows - 1, col: def.location.col + Math.max(1, detail.labelCols + detail.cols.lines.length) - 1 } }
      const table = pivotTableXml(def, model, { cacheId: cache.cacheId, body: area, detail, stale, listed: slicers, format: o.format, raw: old })
      this.table(e, table, cache, xml)
      place(e)
    }
    if (!slicers.size) return
    sliced.slicerId = slicerId
    sliced.columns = model.columns.map((c) => ({ name: c.name, items: c.items.map((x) => ({ label: x.label.toLowerCase(), calc: x.calc !== undefined })), gone: c.gone, hidden: hiddenItems(model, c, g.entries) }))
    if (g.part) o.keep?.slicerItems(g.part, sliced.columns.map((c) => ({ ...c, items: c.items.length })))
  }

  /** Is there room for a report of this size at its place? */
  private fits({ sheetId, def }: Entry, rows: number, cols: number): boolean {
    const { props } = this.wb.getSheet(sheetId)!, at = def.location
    const area = { start: at, end: { row: at.row + rows, col: at.col + cols } }
    return ![...(props.pivots ?? []).filter((p) => p.id !== def.id && p.output).map((p) => p.output!), ...props.merges.filter((m) => !(def.options?.mergeLabels && def.output && rangesIntersect(m, def.output))), ...props.tables.map((t) => t.range)].some((r) => rangesIntersect(r, area))
  }

  /** Does the sheet show something else than the source data gives now? Then Excel has to refresh. */
  private isStale({ sheetId, def }: Entry, cells: CellValue[][]): boolean {
    const sheet = this.wb.getSheet(sheetId)!, at = def.location, out = def.output!
    const width = Math.max(0, ...cells.map((r) => r.length))
    if (out.end.row - at.row + 1 !== cells.length || out.end.col - at.col + 1 !== width) return true
    const same = (a: CellValue, b: CellValue) => a === b || (a ?? '') === (b ?? '') || (typeof a === 'number' && typeof b === 'number' && Math.abs(a - b) <= 1e-9 * Math.max(1, Math.abs(a))) || (!!a && !!b && typeof a === 'object' && typeof b === 'object' && a.code === b.code)
    return cells.some((r, i) => r.some((v, j) => v !== null && (typeof v !== 'string' || isModern(def)) && !same(v, sheet.getValue(at.row + i, at.col + j))))
  }

  private async rawTable(e: Entry, cache: { cacheId: number; name: string }, cacheXml: string): Promise<void> {
    const { def } = e, { keep } = this.o
    const raw = parseEl(await keep!.out.text(def.native!.part))
    keep!.fixDxfs(raw)
    const body = pivotAreas(def)[0]
    if (def.native!.copy) for (const k of Object.keys(raw.attrs)) if (/:uid$/.test(k)) delete raw.attrs[k]
    this.table(e, movedTableXml(raw, def, cache.cacheId, body), cache, cacheXml)
  }

  private table({ sheetId, def }: Entry, xml: string, cache: { name: string }, cacheXml: string): void {
    const name = this.name('xl/pivotTables/pivotTable', ++this.count.table)
    this.add(name, xml, PART_TYPES.table, [{ id: 'rId1', type: `${REL}/pivotCacheDefinition`, target: relativeTarget(name, cache.name) }])
    const rels = this.rels.get(sheetId) ?? []
    rels.push({ id: `rIdCellarPivot${rels.length + 1}`, type: `${REL}/pivotTable`, target: relativeTarget('xl/worksheets/sheet1.xml', name) })
    this.rels.set(sheetId, rels)
    this.written.set(def.id, pivotHash(xml, cacheXml))
  }

  private addCache(old: number | undefined): { cacheId: number; id: string; name: string } {
    let cacheId = old !== undefined && !this.caches.some((c) => c.cacheId === old) ? old : 1
    while (cacheId !== old && this.used.has(cacheId)) cacheId++
    this.used.add(cacheId)
    const c = { cacheId, id: `rIdCellarCache${this.caches.length + 1}`, name: this.name('xl/pivotCache/pivotCacheDefinition', ++this.count.cache) }
    this.caches.push(c)
    return c
  }
  private name(base: string, n: number): string {
    const name = `${base}${n}.xml`
    return this.o.keep ? this.o.keep.out.free(name) : name
  }
  private add(name: string, data: string | Uint8Array, contentType: string, rels: OutRel[] = []): void {
    this.parts.push({ name, data: typeof data === 'string' ? new TextEncoder().encode(data) : data, contentType })
    if (rels.length) this.parts.push({ name: name.replace(/([^/]+)$/, '_rels/$1.rels'), data: new TextEncoder().encode(relsXml(rels)), contentType: '' })
  }
}


/**
 * Columns renamed since the PivotTables were made keep their old names in the cache until it is
 * refreshed, as in Excel: without that, a changed PivotTable could not be written at all.
 */
function withOldNames(source: PivotSource, raw: CacheInfo | undefined): PivotSource {
  const old = raw?.fields.filter((f) => f.database).map((f) => f.name) ?? []
  const lacks = (list: string[], name: string) => !list.some((n) => sameName(n, name))
  const gone = old.filter((n) => lacks(source.headers, n)), fresh = source.headers.filter((n) => lacks(old, n))
  return gone.length && gone.length === fresh.length ? { ...source, headers: source.headers.map((n) => { const i = fresh.indexOf(n); return i < 0 ? n : gone[i] }) } : source
}

/** The data of a group: the source as it is, else as it was before columns of it went, else the copy in the file. */
export async function sourceOf(wb: Workbook, out: PartWriter | undefined, defs: PivotDef[], part: string | undefined, raw: CacheInfo | undefined, only?: 'headers'): Promise<{ data: PivotSource; source: Record<string, string>; old: boolean } | null> {
  const first = defs[0]
  const whole = (s: PivotSource) => defs.every((d) => !missingFields(d, s).length)
  let real: string[] | undefined
  try { real = readPivotSource(wb, first.source, 'headers').headers } catch { /* an empty header, or gone */ }
  const live = knownSource(wb, first, only), names = sourceNames(wb, first.source)
  const now = live && withOldNames(live, raw)
  const mine = now && whole(now) ? { data: now, source: names!, old: now.headers.some((h, i) => !sameName(h, real?.[i] ?? '')) } : null
  // Not one of the names is there any more: more likely the header row went than that all were renamed.
  if (mine && real?.some((h) => mine.data.headers.some((n) => sameName(n, h)))) return mine
  const kept = defs.map((d) => wb.pivotData.get(d.id)).find((k) => k && whole(k.data))
  if (kept) return { data: kept.data, source: { ...kept.source, ...names }, old: true }
  const records = part && raw && wb.preserved?.parts.get(part)?.rels.find((x) => relKind(x.type) === 'pivotCacheRecords')?.part
  if (records && out) {
    const data = only ? { headers: raw.fields.filter((f) => f.database).map((f) => f.name), rows: [] } : cachedSource(raw, (await out.text(records)) ?? '')
    const was = kid(kid(raw.el, 'cacheSource'), 'worksheetSource')
    if (was && whole(data)) return { data, source: names ?? Object.fromEntries(['name', 'ref', 'sheet'].flatMap((k) => (attr(was, k) === undefined ? [] : [[k, attr(was, k)!]]))), old: true }
  }
  // Or some of the PivotTables can still be written.
  return mine ?? (now ? { data: now, source: names!, old: false } : null)
}

function hiddenItems(m: CacheModel, c: CacheModel['columns'][number], entries: Entry[]): Set<number> | null {
  if (!c.data) return null
  for (const { def } of entries) {
    const f = [...def.rows, ...def.cols, ...(def.offReport ?? [])].find((x) => sameName(x.field, c.name))
    const page = def.filters.find((x) => sameName(x.field, c.name))
    const hidden = new Set<number>()
    if (f?.hidden?.length) visibleItems(c.data, { hidden: f.hidden }).forEach((v, i) => { if (!v) hidden.add(c.at[i]) })
    else if (page?.selected) { const want = new Set(page.selected.map((x) => x.toLowerCase())); c.items.forEach((x, i) => { if (!want.has(x.label.toLowerCase())) hidden.add(i) }) }
    if (hidden.size) return hidden
  }
  return null
}

/** The cache definition of the file with its source where it is now. */
function moveSource(xml: string, source: PivotDef['source'], wb: Workbook): string {
  if (source.broken || resolvePivotSource(wb, source).broken) return xml
  return xml.replace(/<(?:[\w.-]+:)?worksheetSource\b[^>]*>/, (tag) => {
    const el = parseEl(tag.endsWith('/>') ? tag : tag.replace(/>$/, '/>'))
    const now = sourceNames(wb, source)!
    if (['name', 'ref', 'sheet'].every((k) => (attr(el, k) ?? '') === (now[k] ?? ''))) return tag
    for (const k of ['name', 'ref', 'sheet']) setAttr(el, k, now[k])
    const next = serialize(el)
    return tag.endsWith('/>') ? next : next.replace(/\/>$/, '>')
  })
}
