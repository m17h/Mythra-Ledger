/** Writes pivotCacheDefinition and pivotCacheRecords parts. */
import type { CellValue } from '../../model/types'
import { isDateFormat } from '../../format'
import { PivotFields, sameName, type PivotFieldData, type PivotItem, type PivotSource } from '../../pivot/fields'
import { groupLimits } from '../../pivot/groups'
import type { PivotDef, PivotGroupField } from '../../pivot/types'
import { escapeXml } from '../ooxml'
import { encodeXString } from '../strings'
import { attr, elementsOf, serialize, type El } from '../preserve/xml'
import type { CacheInfo } from './cache'
import { EXT, NS, NS_R, serialToIso, X14 } from './xml'

export const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
export const text = (s: string): string => escapeXml(encodeXString(s))

/** A field of the cache being written. */
export interface CacheColumn {
  name: string
  /** Its values in the source, encoded; missing for calculated fields. */
  data?: PivotFieldData
  /** Items in file order (those of the opened file first, so slicers keep pointing at the right ones). */
  items: PivotItem[]
  /** Place in `items` of each item of `data`. */
  at: number[]
  /** In `items`, but no longer in the source data. */
  gone: Set<number>
  group?: PivotGroupField
  formula?: string
  /** Values are dates. */
  dates: boolean
  format?: string
}

export interface CacheModel {
  columns: CacheColumn[]
  fields: PivotFields
  source: PivotSource
  /** Position in `columns` of a field; -1 = none. */
  indexOf: (name: string) => number
}

/** The cache fields in file order: source columns, then groups and calculated fields (old ones first). */
export function cacheModel(def: PivotDef, source: PivotSource, raw?: CacheInfo, remembered?: (field: string) => PivotItem[]): CacheModel {
  const fields = new PivotFields(def, source)
  const rawField = (name: string) => raw?.fields.find((f) => sameName(f.name, name))
  const columns: CacheColumn[] = []
  const add = (name: string, data: PivotFieldData, base: PivotFieldData, group?: PivotGroupField) => {
    const old = rawField(name)
    const c: CacheColumn = { name, data, items: [], at: [], gone: new Set(), group, dates: false, format: data.format }
    c.dates = !group && isDateFormat(base.format) && base.items.some((x) => typeof x.value === 'number') && base.items.every((x) => typeof x.value !== 'number' || (x.value >= 0 && x.value < 2958466))
    // Ranges are made anew from their limits; everything else keeps its old places.
    if (group && group.by !== 'items') {
      c.items = data.items
      c.at = data.items.map((_, i) => i)
      columns.push(c)
      return
    }
    const place = new Map<string, number>()
    // The file has dates to the second.
    const keyOf = (x: PivotItem) => (c.dates && typeof x.value === 'number' ? serialToIso(x.value) : x.key)
    for (const x of old?.items ?? []) {
      if (x.calc !== undefined || (group && !data.byLabel.has(x.label.toLowerCase()))) continue
      place.set(keyOf(x), c.items.push(x) - 1)
    }
    if (!group && base === data) for (const x of remembered?.(name) ?? []) if (!place.has(keyOf(x)) && !data.byLabel.has(x.label.toLowerCase())) place.set(keyOf(x), c.items.push(x) - 1)
    data.items.forEach((x, i) => {
      let p = place.get(keyOf(x))
      if (p === undefined || x.calc !== undefined) place.set(keyOf(x), (p = c.items.push(x) - 1))
      else c.items[p] = x
      c.at[i] = p
    })
    const live = new Set(c.at)
    c.items.forEach((_, i) => { if (!live.has(i)) c.gone.add(i) })
    columns.push(c)
  }
  const groups = def.groups ?? []
  source.headers.forEach((h, i) => {
    const own = groups.find((g) => sameName(g.name, g.base) && sameName(g.name, h))
    const base = fields.column(i)
    // Calculated items belong to the field as the report shows it.
    add(h, own ? fields.get(h) : def.calcItems?.some((c) => sameName(c.field, h)) ? fields.get(h) : base, base, own)
  })
  const order = (name: string) => { const i = raw?.fields.findIndex((f) => sameName(f.name, name)) ?? -1; return i < 0 ? 1e6 : i }
  const extra = [
    ...groups.filter((g) => !sameName(g.name, g.base)).map((g) => ({ name: g.name, group: g as PivotGroupField | undefined, formula: undefined as string | undefined })),
    ...(def.calcFields ?? []).map((c) => ({ name: c.name, group: undefined, formula: c.formula as string | undefined }))
  ]
  for (const e of extra.map((x, i) => ({ x, i })).sort((a, b) => order(a.x.name) - order(b.x.name) || a.i - b.i).map((e) => e.x)) {
    if (e.group) add(e.name, fields.get(e.name), fields.get(e.group.base), e.group)
    else columns.push({ name: e.name, items: [], at: [], gone: new Set(), formula: e.formula, dates: false })
  }
  return { columns, fields, source, indexOf: (name) => columns.findIndex((c) => sameName(c.name, name)) }
}

const valueXml = (v: CellValue, dates: boolean, more = ''): string => {
  if (v === null || v === '') return `<m${more}/>`
  if (typeof v === 'number') return dates ? `<d v="${serialToIso(v)}"${more}/>` : `<n v="${v}"${more}/>`
  if (typeof v === 'boolean') return `<b v="${v ? 1 : 0}"${more}/>`
  if (typeof v === 'object') return `<e v="${escapeXml(v.code)}"${more}/>`
  return `<s v="${text(v)}"${more}/>`
}

/** What kinds of values a column holds, in the attributes Excel checks when it loads the cache. */
function contains(items: PivotItem[], dates: boolean): string {
  let min = Infinity, max = -Infinity, integer = true, blank = false, long = false
  const kinds = new Set<string>()
  for (const { value: v, calc } of items) {
    if (calc !== undefined) continue
    if (v === null || v === '') blank = true
    else if (typeof v === 'number') {
      kinds.add('n')
      if (v < min) min = v
      if (v > max) max = v
      if (!Number.isInteger(v)) integer = false
    } else {
      kinds.add(typeof v === 'string' ? 's' : typeof v === 'boolean' ? 'b' : 'e')
      if (typeof v === 'string' && v.length > 255) long = true
    }
  }
  const nums = kinds.has('n'), others = kinds.size - (nums ? 1 : 0)
  const a: string[] = []
  if (nums && !others && !blank) a.push('containsSemiMixedTypes="0"')
  if (nums && dates && !others) a.push('containsNonDate="0"')
  if (nums && dates) a.push('containsDate="1"')
  if (nums && !others) a.push('containsString="0"')
  if (blank) a.push('containsBlank="1"')
  if (kinds.size > 1) a.push('containsMixedTypes="1"')
  if (nums && !dates) a.push('containsNumber="1"', ...(integer ? ['containsInteger="1"'] : []), `minValue="${min}" maxValue="${max}"`)
  if (nums && dates) a.push(`minDate="${serialToIso(min)}" maxDate="${serialToIso(Math.floor(max) + 1)}"`)
  if (long) a.push('longText="1"')
  return a.length ? ` ${a.join(' ')}` : ''
}

export interface CacheWriteOptions {
  source: string
  /** Fields whose items have to be listed (the reports, slicers and groups point at them). */
  listed: Set<number>
  format: (code: string | undefined) => number
  refreshOnLoad: boolean
  records: boolean
  author: string
  raw?: CacheInfo
  /** Id slicers know the cache by. */
  slicerId?: string
}

const KNOWN = new Set(['xmlns', 'xmlns:r', 'r:id', 'refreshedBy', 'refreshedDate', 'createdVersion', 'refreshedVersion', 'minRefreshableVersion', 'recordCount', 'refreshOnLoad', 'saveData', 'invalid', 'upgradeOnRefresh'])
const KNOWN_FIELD = new Set(['name', 'numFmtId', 'formula', 'databaseField'])
const others = (el: El | undefined, known: Set<string>): string =>
  Object.entries(el?.attrs ?? {}).filter(([k]) => !known.has(k)).map(([k, v]) => ` ${k}="${v}"`).join('')

export function cacheDefinitionXml(m: CacheModel, def: PivotDef, o: CacheWriteOptions): string {
  const rawFields = elementsOf(elementsOf(o.raw?.el).find((e) => e.name.endsWith('cacheFields')))
  const rawOf = (name: string) => { const i = o.raw?.fields.findIndex((f) => sameName(f.name, name)) ?? -1; return i < 0 ? undefined : rawFields[i] }
  const columns = m.columns.map((c, i) => {
    const head = `<cacheField name="${text(c.name)}"${others(rawOf(c.name), KNOWN_FIELD)} numFmtId="${o.format(c.format)}"`
    if (c.formula !== undefined) return `${head} formula="${text(c.formula)}" databaseField="0"/>`
    const g = c.group
    const self = !g || sameName(g.name, g.base)
    let xml = head + (self ? '>' : ' databaseField="0">')
    if (self) {
      const items = g ? m.fields.column(m.source.headers.findIndex((h) => sameName(h, c.name))).items : c.items
      const dates = g ? isDateFormat(m.source.formats?.[c.data!.column]) : c.dates
      const listed = !!g || o.listed.has(i)
      // Whatever is listed counts, also what only older data had.
      xml += `<sharedItems${contains(items, dates)}${listed ? ` count="${items.length}">${items.map((x) => valueXml(x.value, dates && x.calc === undefined, x.calc === undefined ? '' : ' f="1"')).join('')}</sharedItems>` : '/>'}`
    }
    const par = m.columns.findLastIndex((x) => x !== c && x.group !== undefined && !sameName(x.group.name, x.group.base) && sameName(x.group.base, c.name))
    if (g) {
      const at = m.indexOf(g.base), base = m.columns[at]
      const values = (self ? m.fields.column(m.source.headers.findIndex((h) => sameName(h, c.name))).items : base.items).filter((x) => x.calc === undefined).map((x) => x.value)
      xml += `<fieldGroup${par >= 0 ? ` par="${par}"` : ''} base="${at}">`
      if (g.by === 'items') {
        const group = new Map<string, number>()
        g.groups.forEach((x) => { const p = c.items.findIndex((y) => sameName(y.label, x.name)); x.items.forEach((label) => group.set(label.toLowerCase(), p)) })
        const own = new Map(c.items.map((x, k) => [x.label.toLowerCase(), k]))
        xml += `<discretePr count="${base.items.length}">${base.items.map((x) => `<x v="${group.get(x.label.toLowerCase()) ?? own.get(x.label.toLowerCase()) ?? 0}"/>`).join('')}</discretePr>`
      } else {
        const { start, end } = groupLimits(g, values)
        const auto = `${g.start === undefined ? '' : ' autoStart="0"'}${g.end === undefined ? '' : ' autoEnd="0"'}`
        xml += g.by === 'number'
          ? `<rangePr${auto} startNum="${start}" endNum="${end}"${g.step === 1 ? '' : ` groupInterval="${g.step}"`}/>`
          : `<rangePr${auto} groupBy="${g.by}" startDate="${serialToIso(start)}" endDate="${serialToIso(end)}"${g.step && g.step > 1 ? ` groupInterval="${g.step}"` : ''}/>`
      }
      xml += `<groupItems count="${c.items.length}">${c.items.map((x) => valueXml(x.value, false, x.calc === undefined ? '' : ' f="1"')).join('')}</groupItems></fieldGroup>`
    } else if (par >= 0) xml += `<fieldGroup par="${par}"/>`
    return xml + '</cacheField>'
  })
  const calc = (def.calcItems ?? []).map((c) => {
    const f = m.indexOf(c.field), x = m.columns[f].items.findIndex((y) => y.calc !== undefined && sameName(y.label, c.name))
    return `<calculatedItem formula="${text(c.formula)}"><pivotArea cacheIndex="1" outline="0" fieldPosition="0"><references count="1"><reference field="${f}" count="1"><x v="${x}"/></reference></references></pivotArea></calculatedItem>`
  })
  const ext = elementsOf(elementsOf(o.raw?.el).find((e) => e.name.endsWith('extLst'))).filter((e) => attr(e, 'uri') !== EXT.cache).map(serialize)
  if (o.slicerId !== undefined) ext.unshift(`<ext uri="${EXT.cache}" xmlns:x14="${X14}"><x14:pivotCacheDefinition pivotCacheId="${o.slicerId}"/></ext>`)
  return `${HEAD}<pivotCacheDefinition xmlns="${NS}" xmlns:r="${NS_R}"${others(o.raw?.el, KNOWN)}${o.records ? ' r:id="rId1"' : ' saveData="0"'}${o.refreshOnLoad ? ' refreshOnLoad="1"' : ''} refreshedBy="${text(o.author)}" refreshedDate="${Date.now() / 86400000 + 25569}" createdVersion="8" refreshedVersion="8" minRefreshableVersion="3" recordCount="${m.source.rows.length}">` +
    `<cacheSource type="worksheet">${o.source}</cacheSource><cacheFields count="${columns.length}">${columns.join('')}</cacheFields>${calc.length ? `<calculatedItems count="${calc.length}">${calc.join('')}</calculatedItems>` : ''}${ext.length ? `<extLst>${ext.join('')}</extLst>` : ''}</pivotCacheDefinition>`
}

/** The source rows; values of listed fields as positions. Chunks, for the text can be long. */
export function cacheRecordsXml(m: CacheModel, listed: Set<number>): Uint8Array {
  const enc = new TextEncoder()
  const chunks: Uint8Array[] = []
  const { rows, headers } = m.source
  // Every distinct value of a column is written once.
  const cells = headers.map((_, i) => {
    const c = m.columns[i], base = m.fields.column(i)
    const shared = listed.has(i) || !!c.group
    return { codes: base.codes, xml: base.items.map((x, k) => (shared ? `<x v="${c.group ? k : c.at[k]}"/>` : valueXml(x.value, c.dates))) }
  })
  let out = `${HEAD}<pivotCacheRecords xmlns="${NS}" xmlns:r="${NS_R}" count="${rows.length}">`
  for (let r = 0; r < rows.length; r++) {
    out += '<r>'
    for (const c of cells) out += c.xml[c.codes[r]]
    out += '</r>'
    if (out.length > 1 << 20) { chunks.push(enc.encode(out)); out = '' }
  }
  chunks.push(enc.encode(out + '</pivotCacheRecords>'))
  if (chunks.length === 1) return chunks[0]
  const all = new Uint8Array(chunks.reduce((n, c) => n + c.length, 0))
  let at = 0
  for (const c of chunks) { all.set(c, at); at += c.length }
  return all
}
