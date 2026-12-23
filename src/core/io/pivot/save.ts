/**
 * Puts the PivotTables of the model into the package leanPackage.ts writes: one pivotTable part per
 * definition, one cache per group of definitions that share their data.
 *
 * What came from the opened file and was not changed goes back as the file had it (moved along with
 * its cells). As soon as one PivotTable of a cache was changed, the cache and that PivotTable are
 * written anew, with everything of the old parts the model has no field for.
 */
import type { RangeAddress } from '../../model/address'
import { formatRange } from '../../model/address'
import type { Workbook } from '../../model/workbook'
import type { CellValue } from '../../model/types'
import { computeReport, isModern } from '../../pivot/compute'
import { sameName, visibleItems } from '../../pivot/fields'
import { pivotAreas } from '../../pivot/getPivotData'
import { readPivotSource, resolvePivotSource } from '../../pivot/source'
import type { PivotDef } from '../../pivot/types'
import { escapeXml } from '../ooxml'
import { relativeTarget, relsXml, type OutPart, type OutRel } from '../preserve/parts'
import { relKind } from '../preserve/claims'
import type { Keeper } from '../preserve/save'
import type { PreservedLoss } from '../preserve/types'
import { attr, elementsOf, kid, kidsNamed, local, parseEl, serialize, setAttr, walk, type El } from '../preserve/xml'
import { pivotHash } from './hash'
import { readCache, type CacheInfo } from './cache'
import { EXT, PART_TYPES } from './xml'
import { cacheDefinitionXml, cacheModel, cacheRecordsXml, HEAD, text, type CacheModel } from './writeCache'
import { alignRaw, movedTableXml, pivotTableXml } from './writeTable'

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

export interface PivotSaveOptions {
  format: (code: string | undefined) => number
  keep: Keeper | null
  losses?: PreservedLoss[]
}

interface Entry { sheetId: string; def: PivotDef; raw: boolean }
interface CacheGroup { part?: string; entries: Entry[] }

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
    for (const g of b.groups()) await b.group(g)
    return b
  }

  sheetRels(sheetId: string): OutRel[] { return this.rels.get(sheetId) ?? [] }
  bookRels(): OutRel[] { return this.caches.map((c) => ({ id: c.id, type: `${REL}/pivotCacheDefinition`, target: relativeTarget('xl/workbook.xml', c.name) })) }
  /** Children of <pivotCaches>. */
  bookEntries(): string { return this.caches.map((c) => `<pivotCache cacheId="${c.cacheId}" r:id="${c.id}"/>`).join('') }

  private lose(message: string, sheet: string): void {
    const l = this.o.losses?.find((x) => x.message === message)
    if (l) { l.count = (l.count ?? 1) + 1; if (!l.sheets?.includes(sheet)) (l.sheets ??= []).push(sheet) } else this.o.losses?.push({ kind: 'pivot', message, count: 1, sheets: [sheet] })
  }

  private groups(): CacheGroup[] {
    const { wb } = this
    const out = new Map<string, CacheGroup>()
    for (const sheet of wb.sheets) {
      for (const def of sheet.props.pivots ?? []) {
        const native = def.native && wb.preserved?.parts.has(def.native.part) ? def.native : undefined
        if (!def.output) { this.lose('PivotTables whose report area was cut by inserted, deleted or moved cells (their values stay)', sheet.name); continue }
        const raw = !!native && !native.edited
        if (!raw && resolvePivotSource(wb, def.source).broken) { this.lose('PivotTables whose source data is gone: Excel gets their values only', sheet.name); continue }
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
    if (rawXml !== undefined && g.entries.every((e) => e.raw)) {
      // As it was. Its records are written as they are.
      const cache = this.addCache(this.oldIds.get(g.part!))
      if (check) return
      const xml = moveSource(rawXml, src, wb)
      const rels: OutRel[] = []
      for (const r of wb.preserved!.parts.get(g.part!)!.rels) { const out = await o.keep!.out.relate(r, r.id, cache.name, { sheetId: '', adj: o.keep!.bookAdjuster(), copy: false }); if (out) rels.push(out) }
      this.add(cache.name, xml, PART_TYPES.cache, rels)
      for (const e of g.entries) await this.rawTable(e, cache, xml)
      return
    }
    if (check) return
    const raw = rawXml === undefined ? undefined : readCache(rawXml)
    let source, model: CacheModel
    try {
      source = readPivotSource(wb, src)
      model = cacheModel(g.entries[0].def, source, raw)
    } catch (e) {
      console.warn('A PivotTable was saved as values only:', e)
      return
    }
    // Items are listed for every field a report, slicer or group points at.
    const listed = new Set<number>()
    const list = (name: string) => { const i = model.indexOf(name); if (i >= 0) listed.add(i) }
    const slicers = new Set<number>()
    for (const name of g.part ? (o.keep?.slicerFields(g.part) ?? []) : []) { const i = model.indexOf(name); if (i >= 0) { listed.add(i); slicers.add(i) } }
    for (const { def } of g.entries) for (const f of [...def.rows, ...def.cols, ...def.filters, ...(def.offReport ?? [])]) list(f.field)
    for (const c of model.columns) if (c.group) list(c.group.base)
    const reports = g.entries.map((e) => {
      try {
        const r = computeReport(e.def, source)
        const stale = this.isStale(e, r.result.cells)
        return { e, ...r, stale }
      } catch (err) {
        console.warn(`${e.def.name} was saved as values only:`, err)
        return null
      }
    }).filter((x) => !!x)
    if (!reports.length) return
    const slicerId = raw?.slicerId ?? (slicers.size ? String(1e9 + (model.source.rows.length % 1e8)) : undefined)
    const cache = this.addCache(g.part ? this.oldIds.get(g.part) : undefined)
    const opt = g.entries.map((e) => e.def.options ?? {})
    const records = !opt.some((x) => x.saveData === false)
    const xml = cacheDefinitionXml(model, g.entries[0].def, {
      source: sourceXml(src, wb), listed, format: o.format, raw, slicerId, records,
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
    }
    if (g.part) o.keep?.slicerItems(g.part, model.columns.map((c) => ({ name: c.name, items: c.items.length, gone: c.gone, hidden: hiddenItems(model, c, g.entries) })))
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

function sourceAttrs(source: PivotDef['source'], wb: Workbook): Record<string, string> {
  const src = resolvePivotSource(wb, source)
  if (src.table !== undefined) return { name: wb.sheets.flatMap((s) => s.props.tables).find((t) => t.id === src.table)!.name }
  if (src.name !== undefined) return { name: src.name }
  return { ref: formatRange(src.range), sheet: wb.getSheet(src.sheetId)!.name }
}
const sourceXml = (src: PivotDef['source'], wb: Workbook) => `<worksheetSource${Object.entries(sourceAttrs(src, wb)).map(([k, v]) => ` ${k}="${text(v)}"`).join('')}/>`

/** The cache definition of the file with its source where it is now. */
function moveSource(xml: string, source: PivotDef['source'], wb: Workbook): string {
  if (source.broken || resolvePivotSource(wb, source).broken) return xml
  return xml.replace(/<(?:[\w.-]+:)?worksheetSource\b[^>]*>/, (tag) => {
    const el = parseEl(tag.endsWith('/>') ? tag : tag.replace(/>$/, '/>'))
    const now = sourceAttrs(source, wb)
    if (['name', 'ref', 'sheet'].every((k) => (attr(el, k) ?? '') === (now[k] ?? ''))) return tag
    for (const k of ['name', 'ref', 'sheet']) setAttr(el, k, now[k])
    const next = serialize(el)
    return tag.endsWith('/>') ? next : next.replace(/\/>$/, '>')
  })
}
