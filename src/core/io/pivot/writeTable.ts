/** Writes pivotTableDefinition parts. */
import { formatRange, type RangeAddress } from '../../model/address'
import { LABEL_FILTER_TYPES, VALUE_FILTER_TYPES } from './read'
import type { PivotDetail, PivotLine } from '../../pivot/compute'
import { orderedItems, sameName, selectedItems, visibleItems, type PivotFieldData } from '../../pivot/fields'
import { DATE_PERIODS } from '../../pivot/filters'
import { valueFieldName } from '../../pivot/items'
import type { PivotAxisField, PivotDef, PivotFilterOp, PivotLabelFilter, PivotLayout, PivotValueFilter } from '../../pivot/types'
import { attr, elementsOf, kid, kidsNamed, parseEl, serialize, setAttr, type El } from '../preserve/xml'
import { HEAD, text, type CacheModel } from './writeCache'
import { AGGS, EXT, NS, NEXT, PREVIOUS, SHOW_AS, str, VALUES, VALUES_REF, X14 } from './xml'

/** Item position that stands for "the levels a closed group leaves out". */
const NONE = 1048832

export interface TableWriteOptions {
  cacheId: number
  /** The report body on the sheet. */
  body: RangeAddress
  detail: PivotDetail
  /** Leave out the lines: the sheet shows an older state and Excel refreshes when it opens the file. */
  stale: boolean
  /** Fields whose items are listed although they are in no area (slicers). */
  listed: Set<number>
  format: (code: string | undefined) => number
  /** The PivotTable as it was in the opened file. */
  raw?: El
}

const on = (name: string, v: boolean | undefined, value = '1') => (v ? ` ${name}="${value}"` : '')
const val = (name: string, v: string | number | undefined) => (v === undefined ? '' : ` ${name}="${typeof v === 'string' ? text(v) : v}"`)

export function pivotTableXml(def: PivotDef, m: CacheModel, o: TableWriteOptions): string {
  const opt = def.options ?? {}
  const layout: PivotLayout = def.layout ?? 'compact'
  const { detail } = o
  const nv = def.values.length
  const onRows = nv > 1 && def.valuesOn === 'rows'
  // Forms as computed: definitions of older versions combine layout and subtotals differently.
  const forms = new Map<string, PivotLayout>()
  for (const l of detail.rows.levels) if (l.field) forms.set(l.field.field.toLowerCase(), l.form)

  interface Placed { axis?: 'axisRow' | 'axisCol' | 'axisPage'; field: PivotAxisField; selected?: string[] }
  const placed = new Map<number, Placed>()
  const at = (name: string) => m.indexOf(name)
  def.rows.forEach((f) => placed.set(at(f.field), { axis: 'axisRow', field: f }))
  def.cols.forEach((f) => placed.set(at(f.field), { axis: 'axisCol', field: f }))
  def.filters.forEach((f) => placed.set(at(f.field), { axis: 'axisPage', field: { field: f.field, name: f.name }, selected: f.selected }))
  for (const f of def.offReport ?? []) if (!placed.has(at(f.field))) placed.set(at(f.field), { field: f })
  for (const i of o.listed) if (!placed.has(i)) placed.set(i, { field: { field: m.columns[i].name } })

  const rawField = (i: number): El | undefined => o.raw && rawFieldNames(o.raw, i)
  /** Position of each cache item in the pivot field's own list. */
  const positions = new Map<number, number[]>()
  const dataFields = new Set(def.values.map((v) => at(v.field)))
  const isNone = def.subtotals === 'none'

  const fieldXml = m.columns.map((c, i) => {
    const p = placed.get(i)
    const f = p?.field
    const calc = c.formula !== undefined
    const form = f ? (forms.get(c.name.toLowerCase()) ?? f.layout ?? layout) : layout
    const inner = p && (p.axis === 'axisRow' ? def.rows : p.axis === 'axisCol' ? def.cols : []).at(-1)?.field === f?.field
    const noSubs = calc || (p && (isNone || f!.subtotals === false))
    let a = on('axis', !!p?.axis, p?.axis) + on('dataField', dataFields.has(i)) + val('name', f?.name)
    const fmt = c.group || calc ? 0 : o.format(c.format)
    a += on('numFmtId', !!fmt && c.dates, String(fmt)) + on('compact', form !== 'compact', '0') + on('outline', form === 'tabular', '0')
    if (calc) a += ' dragToRow="0" dragToCol="0" dragToPage="0"'
    a += on('multipleItemSelectionAllowed', p?.axis === 'axisPage' && !!p.selected && p.selected.length !== 1)
    a += on('showAll', !f?.showEmpty, '0') + on('insertBlankRow', f?.blankRow)
    const below = f && p.axis === 'axisRow' && (f.subtotalAt ?? def.subtotals ?? (layout === 'tabular' ? undefined : 'top')) === 'bottom'
    a += on('subtotalTop', !!below, '0')
    a += on('measureFilter', !!f?.valueFilter)
    const sort = f?.sortByValue ? f.sortByValue.order : f?.order ? undefined : f?.sort
    a += on('sortType', !!sort, sort === 'desc' ? 'descending' : 'ascending')
    a += on('defaultSubtotal', !!noSubs, '0')
    if (!noSubs) for (const fn of f?.subtotalFns ?? []) a += ` ${AGGS[fn].attr}="1"`
    let kids = ''
    if (p && c.data) {
      const order = itemOrder(c.items, c.data, c.at, f!, c.gone)
      const pos: number[] = []
      order.forEach((x, k) => (pos[x] = k))
      positions.set(i, pos)
      const shown = p.axis === 'axisPage' ? (p.selected && p.selected.length !== 1 ? selectedItems(c.data, p.selected)! : null) : visibleItems(c.data, { hidden: f!.hidden })
      const back = new Map(c.at.map((x, k) => [x, k]))
      const closed = new Set((f!.collapsed ?? []).map((x) => x.toLowerCase()))
      const captions = new Map(Object.entries(f!.captions ?? {}).map(([k, v]) => [k.toLowerCase(), v]))
      const items = order.map((x) => {
        const it = c.items[x], low = it.label.toLowerCase(), code = back.get(x)
        const hide = shown && code !== undefined && !shown[code]
        return `<item${val('n', captions.get(low))}${on('f', it.calc !== undefined)}${on('h', !!hide)}${on('sd', closed.has(low), '0')}${on('m', c.gone.has(x))} x="${x}"/>`
      })
      if (!noSubs) items.push(...(f!.subtotalFns?.length && !inner ? f!.subtotalFns.map((fn) => `<item t="${AGGS[fn].item}"/>`) : ['<item t="default"/>']))
      kids += `<items count="${items.length}">${items.join('')}</items>`
    }
    if (f?.sortByValue && nv) {
      const other = def.rows.includes(f) ? def.cols : def.rows
      const refs = (f.sortByValue.at ?? []).flatMap((label, k) => (other[k] ? [`<reference field="${at(other[k].field)}" count="1" selected="0"><x v="\u0002${at(other[k].field)}|${text(label)}\u0002"/></reference>`] : []))
      refs.unshift(`<reference field="${VALUES_REF}" count="1" selected="0"><x v="${Math.min(nv - 1, f.sortByValue.value)}"/></reference>`)
      kids += `<autoSortScope><pivotArea dataOnly="0" outline="0" fieldPosition="0"><references count="${refs.length}">${refs.join('')}</references></pivotArea></autoSortScope>`
    }
    const raw = rawField(i)
    const ext = keptExt(raw, EXT.field)
    if (f?.repeatLabels) ext.unshift(`<ext uri="${EXT.field}" xmlns:x14="${X14}"><x14:pivotField fillDownLabels="1"/></ext>`)
    if (ext.length) kids += `<extLst>${ext.join('')}</extLst>`
    a += otherAttrs(raw, FIELD_ATTRS)
    return kids ? `<pivotField${a}>${kids}</pivotField>` : `<pivotField${a}/>`
  })

  // Item positions of the other axis are known only now.
  fieldXml.forEach((xml, i) => {
    fieldXml[i] = xml.replace(/\u0002(\d+)\|([^\u0002]*)\u0002/g, (_m, f: string, label: string) => String(positions.get(Number(f))?.[m.columns[Number(f)].items.findIndex((x) => text(x.label).toLowerCase() === label.toLowerCase())] ?? 0))
  })

  // -- Lines ---------------------------------------------------------------------
  const axis = (which: 'rows' | 'cols') => {
    const info = detail[which]
    const fields = info.levels.map((l) => (l.field ? at(l.field.field) : VALUES))
    const valuesLevel = fields.indexOf(VALUES)
    const items = info.lines.map((l) => lineXml(l))
    function lineXml(l: PivotLine): string {
      if (l.kind === 'only') return '<i/>'
      const i = l.value > 0 ? ` i="${l.value}"` : ''
      if (l.kind === 'grand') return `<i t="grand"${i}><x/></i>`
      const full: number[] = []
      let k = 0
      for (let level = 0; level <= l.to; level++) {
        if (level === valuesLevel) full.push(Math.max(0, l.value))
        else {
          const code = l.path[k++]
          full.push(code === undefined ? NONE : positions.get(fields[level])![m.columns[fields[level]].at[code]])
        }
      }
      const t = l.kind === 'subtotal' ? (l.fn ? AGGS[l.fn].item : 'default') : l.kind === 'blank' ? 'blank' : undefined
      const from = t ? l.to : l.from
      return `<i${on('t', !!t, t)}${from ? ` r="${from}"` : ''}${i}>${full.slice(from).map((v) => (v ? `<x v="${v}"/>` : '<x/>')).join('')}</i>`
    }
    const name = which === 'rows' ? 'row' : 'col'
    const lines = items.length ? items : which === 'cols' ? ['<i/>'] : []
    return (fields.length ? `<${name}Fields count="${fields.length}">${fields.map((x) => `<field x="${x}"/>`).join('')}</${name}Fields>` : '') +
      (o.stale || !lines.length ? '' : `<${name}Items count="${lines.length}">${lines.join('')}</${name}Items>`)
  }
  const rows = axis('rows')
  const cols = axis('cols')

  const pages = def.filters.map((f) => {
    const i = at(f.field), c = m.columns[i]
    const one = f.selected?.length === 1 ? c.items.findIndex((x) => sameName(x.label, f.selected![0])) : -1
    return `<pageField fld="${i}"${one >= 0 ? ` item="${positions.get(i)![one]}"` : ''} hier="-1"/>`
  })

  const rawData = kidsNamed(kid(o.raw, 'dataFields'), 'dataField')
  const data = def.values.map((v) => {
    const f = at(v.field)
    const show = SHOW_AS[v.showAs ?? 'normal']
    let baseField = 0, baseItem = 0
    if (v.baseField !== undefined) {
      baseField = Math.max(0, at(v.baseField))
      const b = v.baseItem
      if (b && 'rel' in b) baseItem = b.rel === 'next' ? NEXT : PREVIOUS
      else if (b) {
        const x = m.columns[baseField].items.findIndex((y) => sameName(y.label, b.item))
        baseItem = positions.get(baseField)?.[x] ?? 0
      }
    }
    const raw = rawData.find((r) => str(r, 'name') === valueFieldName(v) && attr(r, 'fld') === String(f))
    const ext = keptExt(raw, EXT.data)
    if (show.ext) ext.unshift(`<ext uri="${EXT.data}" xmlns:x14="${X14}"><x14:dataField pivotShowAs="${show.ext}"/></ext>`)
    const fmt = v.numberFormat ? o.format(v.numberFormat) : v.showAs && isPercent(v.showAs) ? 10 : 0
    const a = `${val('name', valueFieldName(v))} fld="${f}"${on('subtotal', v.agg !== 'sum', AGGS[v.agg].file)}${val('showDataAs', show.file)} baseField="${baseField}" baseItem="${baseItem}"${on('numFmtId', !!fmt, String(fmt))}`
    return ext.length ? `<dataField${a}><extLst>${ext.join('')}</extLst></dataField>` : `<dataField${a}/>`
  })

  // -- Filters ---------------------------------------------------------------------
  let id = 0
  // Of a report filter, and of dates that are grouped themselves, the range stands apart.
  const apart = new Map((def.offReport ?? []).filter((f) => f.labelFilter).map((f) => [at(f.field), f.labelFilter!]))
  const filters = [...placed].flatMap(([i, p]) => [
    ...(apart.has(i) || p.field.labelFilter ? [labelFilterXml(i, apart.get(i) ?? p.field.labelFilter!, ++id, p.field.name ?? m.columns[i].name)] : []),
    ...(p.field.valueFilter && nv ? [valueFilterXml(i, p.field.valueFilter, ++id)] : [])
  ])

  // -- Root ------------------------------------------------------------------------
  const own = def.valuesLayout ?? layout
  const colLevels = detail.cols.levels.length
  const onlyValues = colLevels === 1 && !detail.cols.levels[0].field
  const wrap = opt.filterWrap && opt.filterWrap > 0 ? opt.filterWrap : 0
  const n = def.filters.length
  const lanes = wrap ? Math.ceil(n / wrap) : 1
  const longest = wrap ? Math.min(wrap, n) : n
  const area = n ? ` rowPageCount="${opt.filtersOver ? lanes : longest}" colPageCount="${opt.filtersOver ? longest : lanes}"` : ''
  const so = def.styleOptions ?? {}
  const table = keptExt(o.raw, EXT.table)
  table.unshift(`<ext uri="${EXT.table}" xmlns:x14="${X14}"><x14:pivotTableDefinition${val('altText', opt.altTitle)}${val('altTextSummary', opt.altText)}${on('hideValuesRow', !opt.valuesRow)}/></ext>`)
  const root = `<pivotTableDefinition xmlns="${NS}"${otherAttrs(o.raw, ROOT_ATTRS)} name="${text(def.name)}" cacheId="${o.cacheId}"${on('dataOnRows', onRows)}${onRows || nv > 1 ? val('dataPosition', def.valuesAt !== undefined && def.valuesAt < (onRows ? def.rows : def.cols).length ? def.valuesAt : undefined) : ''}` +
    (o.raw ? '' : ' applyNumberFormats="0" applyBorderFormats="0" applyFontFormats="0" applyPatternFormats="0" applyAlignmentFormats="0" applyWidthHeightFormats="1"') +
    ` dataCaption="${o.raw ? (attr(o.raw, 'dataCaption') ?? 'Values') : 'Values'}"${val('grandTotalCaption', opt.grandTotalCaption)}${opt.errorText === undefined ? '' : `${val('errorCaption', opt.errorText)} showError="1"`}${opt.emptyText === undefined ? '' : opt.emptyText === '0' ? ' showMissing="0"' : val('missingCaption', opt.emptyText)}` +
    ` updatedVersion="8" minRefreshableVersion="3"${on('showDrill', opt.showButtons === false, '0')}${on('enableDrill', opt.showDetails === false, '0')}${on('preserveFormatting', opt.keepFormat === false, '0')}${on('useAutoFormatting', opt.autofit !== false)}${on('pageWrap', !!wrap, String(wrap))}${on('pageOverThenDown', opt.filtersOver)}` +
    // The total row is "for columns" in the file.
    `${on('rowGrandTotals', def.rowGrandTotals === false, '0')}${on('colGrandTotals', def.colGrandTotals === false, '0')}${on('mergeItem', opt.mergeLabels)}${o.raw ? '' : ' itemPrintTitles="1"'} createdVersion="${o.raw ? (attr(o.raw, 'createdVersion') ?? 8) : 8}"` +
    ` indent="${opt.indent === undefined ? 0 : opt.indent === 0 ? 127 : opt.indent - 1}"${on('showHeaders', opt.showHeaders === false, '0')}${on('compact', layout !== 'compact', '0')}${on('compactData', own !== 'compact', '0')}${on('outline', layout !== 'tabular')}${on('outlineData', own !== 'tabular')}` +
    `${on('multipleFieldFilters', !opt.multipleFilters, '0')}${val('rowHeaderCaption', opt.rowCaption)}${val('colHeaderCaption', opt.colCaption)}>` +
    `<location ref="${formatRange(o.body)}" firstHeaderRow="${onlyValues && detail.headerRows === 1 ? 0 : 1}" firstDataRow="${detail.headerRows}" firstDataCol="${detail.labelCols}"${area}/>` +
    `<pivotFields count="${fieldXml.length}">${fieldXml.join('')}</pivotFields>${rows}${cols}` +
    (pages.length ? `<pageFields count="${pages.length}">${pages.join('')}</pageFields>` : '') +
    (data.length ? `<dataFields count="${data.length}">${data.join('')}</dataFields>` : '') + '\u0001' +
    `<pivotTableStyleInfo${val('name', def.style || undefined)} showRowHeaders="${so.rowHeaders === false ? 0 : 1}" showColHeaders="${so.colHeaders === false ? 0 : 1}" showRowStripes="${so.rowStripes ? 1 : 0}" showColStripes="${so.colStripes ? 1 : 0}" showLastColumn="1"/>` +
    (filters.length ? `<filters count="${filters.length}">${filters.join('')}</filters>` : '') + `<extLst>${table.join('')}</extLst></pivotTableDefinition>`
  return HEAD + root.replace('\u0001', () => (o.raw ? keptFormats(o.raw, root.replace('\u0001', '')) : ''))
}

const isPercent = (m: string) => /^percent/.test(m)

/** Items of a pivot field in the order the field lists them. */
function itemOrder(items: CacheModel['columns'][number]['items'], data: PivotFieldData, at: number[], f: PivotAxisField, gone: Set<number>): number[] {
  const order = orderedItems(data, { sort: f.sort ?? (f.sortByValue ? undefined : f.sort), order: f.order }, true).map((c) => at[c])
  const seen = new Set<number>()
  const out = order.filter((x) => !seen.has(x) && seen.add(x))
  items.forEach((_, i) => { if (!seen.has(i) && gone.has(i)) out.push(i) })
  return out
}

function rawFieldNames(raw: El, i: number): El | undefined {
  return (raw as El & { byField?: (El | undefined)[] }).byField?.[i]
}
/** Tell the writer which old pivotField belongs to which field of the new cache. */
export function alignRaw(raw: El, was: string[], columns: { name: string }[]): El {
  const list = kidsNamed(kid(raw, 'pivotFields'), 'pivotField')
  ;(raw as El & { byField?: (El | undefined)[] }).byField = columns.map((c) => list[was.findIndex((n) => sameName(n, c.name))])
  return raw
}

const ROOT_ATTRS = new Set(['xmlns', 'name', 'cacheId', 'dataOnRows', 'dataPosition', 'dataCaption', 'grandTotalCaption', 'errorCaption', 'showError', 'missingCaption', 'showMissing', 'updatedVersion', 'minRefreshableVersion', 'showDrill', 'enableDrill',
  'preserveFormatting', 'useAutoFormatting', 'pageWrap', 'pageOverThenDown', 'rowGrandTotals', 'colGrandTotals', 'mergeItem', 'createdVersion', 'indent', 'showHeaders', 'compact', 'compactData', 'outline', 'outlineData', 'multipleFieldFilters', 'rowHeaderCaption', 'colHeaderCaption'])
const FIELD_ATTRS = new Set(['axis', 'dataField', 'name', 'numFmtId', 'compact', 'outline', 'dragToRow', 'dragToCol', 'dragToPage', 'multipleItemSelectionAllowed', 'showAll', 'insertBlankRow', 'subtotalTop', 'measureFilter', 'sortType', 'defaultSubtotal',
  ...Object.values(AGGS).map((a) => a.attr)])
const otherAttrs = (el: El | undefined, known: Set<string>) => Object.entries(el?.attrs ?? {}).filter(([k]) => !known.has(k)).map(([k, v]) => ` ${k}="${v}"`).join('')
const keptExt = (el: El | undefined, own: string): string[] => kidsNamed(kid(el, 'extLst'), 'ext').filter((e) => attr(e, 'uri') !== own).map(serialize)

/** Formats and chart formats point at fields and items by position: they stay while those do. */
function keptFormats(raw: El, now: string): string {
  const next = parseEl(now)
  const shape = (el: El) => JSON.stringify([
    kidsNamed(kid(el, 'pivotFields'), 'pivotField').map((f) => [attr(f, 'axis'), kidsNamed(kid(f, 'items'), 'item').map((x) => attr(x, 'x') ?? attr(x, 't'))]),
    ...['rowFields', 'colFields', 'pageFields', 'dataFields'].map((l) => elementsOf(kid(el, l)).map((x) => attr(x, 'x') ?? attr(x, 'fld')))
  ])
  if (shape(raw) !== shape(next)) return ''
  return ['formats', 'conditionalFormats', 'chartFormats'].map((n) => kid(raw, n)).filter((x) => !!x).map((x) => serialize(x!)).join('')
}

const OPERATORS: Record<PivotFilterOp, string | undefined> = { equals: undefined, notEquals: 'notEqual', greaterThan: 'greaterThan', greaterThanOrEqual: 'greaterThanOrEqual', lessThan: 'lessThan', lessThanOrEqual: 'lessThanOrEqual', between: undefined, notBetween: undefined }
const custom = (op: string | undefined, v: string | number) => `<customFilter${on('operator', !!op, op)} val="${typeof v === 'string' ? text(v) : v}"/>`
function customFilters(op: PivotFilterOp, a: string | number, b: string | number | undefined): string {
  if (op === 'between') return `<customFilters and="1">${custom('greaterThanOrEqual', a)}${custom('lessThanOrEqual', b ?? a)}</customFilters>`
  if (op === 'notBetween') return `<customFilters>${custom('lessThan', a)}${custom('greaterThan', b ?? a)}</customFilters>`
  return `<customFilters>${custom(OPERATORS[op], a)}</customFilters>`
}
const filterXml = (attrs: string, criteria: string, more = '') => `<filter${attrs}><autoFilter ref="A1"><filterColumn colId="0">${criteria}</filterColumn></autoFilter>${more}</filter>`
const WHOLE_DAYS = '<extLst><ext uri="{0605FD5F-26C8-4aeb-8148-2DB25E43C511}" xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"><x15:pivotFilter useWholeDay="1"/></ext></extLst>'

function labelFilterXml(fld: number, f: PivotLabelFilter, id: number, name: string): string {
  const type = LABEL_FILTER_TYPES(f)
  const head = ` fld="${fld}" type="${type}" evalOrder="-1" id="${id}"`
  if (f.op === 'period') return filterXml(head, `<dynamicFilter type="${String(f.value) in DATE_PERIODS ? f.value : 'today'}"/>`)
  // Ranges of whole days, as timelines set them.
  if (f.date && f.op === 'between') return filterXml(`${head}${val('name', name)}`, customFilters('between', Number(f.value), Number(f.value2 ?? f.value)), WHOLE_DAYS)
  if (f.date) return filterXml(head, customFilters(f.op as PivotFilterOp, Number(f.value), f.value2 === undefined ? undefined : Number(f.value2)))
  const v = String(f.value)
  const strings = `${val('stringValue1', v)}${f.value2 === undefined ? '' : val('stringValue2', String(f.value2))}`
  // Wildcards typed by the user are literal characters here.
  const lit = v.replace(/[*?~]/g, '~$&')
  const patterns: Partial<Record<PivotLabelFilter['op'], [string, boolean]>> = { beginsWith: [`${lit}*`, false], notBeginsWith: [`${lit}*`, true], endsWith: [`*${lit}`, false], notEndsWith: [`*${lit}`, true], contains: [`*${lit}*`, false], notContains: [`*${lit}*`, true] }
  const p = patterns[f.op]
  return filterXml(head + strings, p ? `<customFilters>${custom(p[1] ? 'notEqual' : undefined, p[0])}</customFilters>` : customFilters(f.op as PivotFilterOp, v, f.value2 === undefined ? undefined : String(f.value2)))
}

function valueFilterXml(fld: number, f: PivotValueFilter, id: number): string {
  if (f.op === 'top' || f.op === 'bottom') {
    const { unit, value } = f as Extract<PivotValueFilter, { unit: string }>
    return filterXml(` fld="${fld}" type="${unit === 'items' ? 'count' : unit}" evalOrder="-1" id="${id}" iMeasureFld="${f.by}"`, `<top10${on('top', f.op === 'bottom', '0')}${on('percent', unit === 'percent')} val="${value}" filterVal="${value}"/>`)
  }
  const c = f as Extract<PivotValueFilter, { op: PivotFilterOp }>
  return filterXml(` fld="${fld}" type="${VALUE_FILTER_TYPES(c.op)}" evalOrder="-1" id="${id}" iMeasureFld="${c.by}"`, customFilters(c.op, c.value, c.value2))
}

/** An unchanged PivotTable at its present place, name and cache. */
export function movedTableXml(raw: El, def: PivotDef, cacheId: number, body: RangeAddress): string {
  setAttr(raw, 'name', def.name)
  setAttr(raw, 'cacheId', cacheId)
  setAttr(kid(raw, 'location')!, 'ref', formatRange(body))
  return HEAD + serialize(raw)
}
