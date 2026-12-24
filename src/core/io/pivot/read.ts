/**
 * Native PivotTables of an opened file -> PivotDef. The parts themselves stay in the preservation
 * layer (see ../preserve/README.md); a definition points at its part and is written back from it
 * while nothing about the report changed.
 *
 * Three outcomes per PivotTable:
 *  - understood: a live definition
 *  - well formed, but using something the app cannot recompute: `readOnly` says what
 *  - parts that contradict each other: no definition, the parts are kept as they are
 */
import { MAX_COLS, MAX_ROWS, parseRange, type RangeAddress } from '../../model/address'
import { newId, type Workbook } from '../../model/workbook'
import { builtinFormat } from '../../format'
import { compilePivotFormula } from '../../pivot/formula'
import { calcFieldNames, type PivotAxisInfo, type PivotLine } from '../../pivot/compute'
import { orderedItems, type PivotFieldData, type PivotItem } from '../../pivot/fields'
import { resolvePivotSource } from '../../pivot/source'
import { rangeApart } from '../../pivot/fieldFilter'
import { DATE_PERIODS } from '../../pivot/filters'
import { pivotCellKey, PivotError, pivotPathKey, valueFieldName } from '../../pivot/items'
import type { PivotAxisField, PivotDef, PivotFilterOp, PivotLabelFilter, PivotLayout, PivotOptions, PivotReportMap, PivotValueField, PivotValueFilter } from '../../pivot/types'
import { keptParts, keptRels, keptText, relKind } from '../preserve'
import type { StyleSource } from '../preserve/styles'
import { attr, elementsOf, kid, kidsNamed, parseEl, type El } from '../preserve/xml'
import { pivotHash } from './hash'
import { readCache, DamagedPivot, type CacheInfo } from './cache'
import { AGG_NAMES, AGGS, EXT, flag, NEXT, num, PREVIOUS, SHOW_AS, str, VALUES, VALUES_REF } from './xml'

export interface ReadContext {
  wb: Workbook
  /** Number formats of the file by id. */
  formats: Map<number, string>
}

/**
 * Give the sheets of a file that was just opened their live PivotTables. `marks` names the
 * definitions of the app's own metadata that were also written as real PivotTables: when those are
 * as we wrote them the definition stands, otherwise another program changed the file and its
 * version counts.
 */
export async function addNativePivots(wb: Workbook, styles: StyleSource, marks: Map<string, string>): Promise<void> {
  const live = new Set<string>()
  const found = await readPivots({ wb, formats: styles.customFormats() })
  for (const sheet of wb.sheets) {
    const own = sheet.props.pivots ?? []
    const native: PivotDef[] = []
    for (const def of found.get(sheet.id) ?? []) {
      live.add(def.native!.part)
      const mine = own.find((p) => marks.has(p.id) && p.name === def.name)
      if (!mine) native.push(def)
      else if (marks.get(mine.id) === pivotHash((await keptText(wb, def.native!.part))!, (await keptText(wb, def.cache!))!)) native.push({ ...mine, native: def.native, cache: def.cache, source: def.source.broken ? mine.source : def.source })
      else native.push({ ...def, id: mine.id, ...(mine.autoRefresh ? { autoRefresh: true } : {}) })
    }
    const list = [...own.filter((p) => !marks.has(p.id)), ...native]
    if (list.length || own.length) sheet.props.pivots = list
  }
  if (wb.preserved && live.size) wb.preserved.livePivots = live
}

/** All pivots of the opened file, by sheet id. */
export async function readPivots(ctx: ReadContext): Promise<Map<string, PivotDef[]>> {
  const out = new Map<string, PivotDef[]>()
  const { wb } = ctx
  const caches = new Map<string, CacheInfo | null>()
  for (const sheet of wb.sheets) {
    for (const part of keptParts(wb, sheet.id, 'pivotTable')) {
      try {
        const cachePart = keptRels(wb, part).find((r) => relKind(r.type) === 'pivotCacheDefinition')?.part
        const xml = await keptText(wb, part)
        if (!cachePart || !xml) continue
        if (!caches.has(cachePart)) {
          const text = await keptText(wb, cachePart)
          caches.set(cachePart, null)
          if (text) caches.set(cachePart, readCache(text))
        }
        const cache = caches.get(cachePart)
        if (!cache) continue
        const def = readPivot(ctx, sheet.id, part, cachePart, parseEl(xml), cache)
        out.set(sheet.id, [...(out.get(sheet.id) ?? []), def])
      } catch (e) {
        // Kept and written back unchanged, just not live.
        if (!(e instanceof DamagedPivot)) console.warn(`PivotTable ${part} was not read:`, e)
      }
    }
  }
  return out
}

const LABEL_FILTERS: Record<string, PivotLabelFilter['op']> = {
  captionEqual: 'equals', captionNotEqual: 'notEquals', captionBeginsWith: 'beginsWith', captionNotBeginsWith: 'notBeginsWith',
  captionEndsWith: 'endsWith', captionNotEndsWith: 'notEndsWith', captionContains: 'contains', captionNotContains: 'notContains',
  captionGreaterThan: 'greaterThan', captionGreaterThanOrEqual: 'greaterThanOrEqual', captionLessThan: 'lessThan', captionLessThanOrEqual: 'lessThanOrEqual',
  captionBetween: 'between', captionNotBetween: 'notBetween',
  dateEqual: 'equals', dateNotEqual: 'notEquals', dateOlderThan: 'lessThan', dateOlderThanOrEqual: 'lessThanOrEqual',
  dateNewerThan: 'greaterThan', dateNewerThanOrEqual: 'greaterThanOrEqual', dateBetween: 'between', dateNotBetween: 'notBetween'
}
const VALUE_FILTERS: Record<string, PivotFilterOp> = {
  valueEqual: 'equals', valueNotEqual: 'notEquals', valueGreaterThan: 'greaterThan', valueGreaterThanOrEqual: 'greaterThanOrEqual',
  valueLessThan: 'lessThan', valueLessThanOrEqual: 'lessThanOrEqual', valueBetween: 'between', valueNotBetween: 'notBetween'
}
/** File names of the filter types, for the writer. */
export const LABEL_FILTER_TYPES = (f: PivotLabelFilter): string =>
  f.op === 'period' ? String(f.value) : Object.keys(LABEL_FILTERS).find((k) => LABEL_FILTERS[k] === f.op && k.startsWith(f.date ? 'date' : 'caption'))!
export const VALUE_FILTER_TYPES = (op: PivotFilterOp): string => Object.keys(VALUE_FILTERS).find((k) => VALUE_FILTERS[k] === op)!

function readFilter(el: El, unsupported: (why: string) => void): { label?: PivotLabelFilter; value?: PivotValueFilter } {
  const type = attr(el, 'type') ?? ''
  const column = kid(kid(el, 'autoFilter'), 'filterColumn')
  if (type in DATE_PERIODS) return { label: { op: 'period', value: type, date: true } }
  if (type in LABEL_FILTERS) {
    const op = LABEL_FILTERS[type]
    if (type.startsWith('date')) {
      const vals = kidsNamed(kid(column, 'customFilters'), 'customFilter').map((c) => num(c, 'val'))
      if (vals[0] === undefined) unsupported('it has a date filter this app does not know')
      return { label: { op, date: true, value: vals[0] ?? 0, ...(vals[1] === undefined ? {} : { value2: vals[1] }) } }
    }
    const value2 = str(el, 'stringValue2')
    return { label: { op, value: str(el, 'stringValue1') ?? '', ...(value2 === undefined ? {} : { value2 }) } }
  }
  const by = num(el, 'iMeasureFld') ?? 0
  if (type in VALUE_FILTERS) {
    const vals = kidsNamed(kid(column, 'customFilters'), 'customFilter').map((c) => num(c, 'val') ?? 0)
    return { value: { op: VALUE_FILTERS[type], by, value: vals[0] ?? 0, ...(vals.length > 1 ? { value2: vals[1] } : {}) } }
  }
  const top = kid(column, 'top10')
  if ((type === 'count' || type === 'percent' || type === 'sum') && top) return { value: { op: flag(top, 'top', true) ? 'top' : 'bottom', by, value: num(top, 'val') ?? 10, unit: type === 'count' ? 'items' : type } }
  unsupported('it has a filter this app does not know')
  return {}
}

export function readPivot(ctx: ReadContext, sheetId: string, part: string, cachePart: string, el: El, cache: CacheInfo): PivotDef {
  const { wb } = ctx
  let readOnly = cache.unsupported
  const unsupported = (why: string) => { readOnly ??= why }
  if (kid(el, 'pivotHierarchies')) unsupported('it is based on a cube or the Data Model')
  const damaged = (why: string): never => { throw new DamagedPivot(why) }

  const loc = kid(el, 'location')
  const ref = parseRange(attr(loc, 'ref') ?? '') ?? damaged('no location')
  const pivotFields = kidsNamed(kid(el, 'pivotFields'), 'pivotField')
  if (pivotFields.length !== cache.fields.length) damaged('fields do not match the cache')

  // Items of each pivot field: position -> cache item.
  const itemsOf = pivotFields.map((f, i) => kidsNamed(kid(f, 'items'), 'item').filter((x) => (attr(x, 't') ?? 'data') === 'data').map((x) => { const code = num(x, 'x') ?? 0; return { el: x, code, item: cache.fields[i].items[code] ?? damaged('an item is missing in the cache') } }))
  const names = pivotFields.map((_, i) => cache.fields[i].name)
  const data = pivotFields.map((_, i): PivotFieldData => {
    const f = cache.fields[i]
    return { name: f.name, items: f.items, codes: new Int32Array(0), byLabel: new Map(), group: f.group, column: i }
  })

  // -- Values ----------------------------------------------------------------
  const formatOf = (id: number | undefined) => (id ? (ctx.formats.get(id) ?? builtinFormat(id)) : undefined)
  const values = kidsNamed(kid(el, 'dataFields'), 'dataField').map((d): PivotValueField => {
    const fld = num(d, 'fld') ?? 0
    const field = names[fld] ?? damaged('a value field is missing')
    const agg = AGG_NAMES.find((a) => AGGS[a].file === (attr(d, 'subtotal') ?? 'sum')) ?? 'sum'
    const v: PivotValueField = { field, agg }
    // The name Excel gives is left to change with the function.
    const name = str(d, 'name')
    if (name !== undefined && name !== valueFieldName(v)) v.name = name
    const ext = kidsNamed(kid(d, 'extLst'), 'ext').flatMap(elementsOf)
    if (ext.some((x) => attr(x, 'isCountDistinct') === '1')) unsupported('it counts distinct items, which needs the Data Model')
    const show = ext.map((x) => attr(x, 'pivotShowAs')).find(Boolean) ?? attr(d, 'showDataAs')
    const mode = (Object.keys(SHOW_AS) as (keyof typeof SHOW_AS)[]).find((k) => show !== undefined && (SHOW_AS[k].file === show || SHOW_AS[k].ext === show))
    if (mode && mode !== 'normal') {
      v.showAs = mode
      if (needsBaseField(mode)) {
        const b = num(d, 'baseField') ?? 0
        v.baseField = names[b]
        const at = num(d, 'baseItem') ?? 0
        if (needsBaseItem(mode)) {
          const item = itemsOf[b]?.[at]?.item
          v.baseItem = at === PREVIOUS ? { rel: 'previous' } : at === NEXT ? { rel: 'next' } : item ? { item: item.label } : { rel: 'previous' }
        }
      }
    }
    const fmt = formatOf(num(d, 'numFmtId'))
    if (fmt && fmt !== 'General') v.numberFormat = fmt
    return v
  })

  // -- Layout ------------------------------------------------------------------
  const indexes = (list: string) => kidsNamed(kid(el, list), 'field').map((f) => num(f, 'x') ?? 0)
  const rowIdx = indexes('rowFields')
  const colIdx = indexes('colFields')
  const formOf = (f: El): PivotLayout => (!flag(f, 'outline', true) ? 'tabular' : flag(f, 'compact', true) ? 'compact' : 'outline')
  const compact = flag(el, 'compact', true)
  const rowEls = rowIdx.filter((i) => i >= 0).map((i) => pivotFields[i])
  // The report layout is what its fields agree on; `compact` decides on "Row Labels" or field names.
  const outer = rowEls[0] ?? colIdx.filter((i) => i >= 0).map((i) => pivotFields[i])[0]
  const layout: PivotLayout = compact ? 'compact' : outer ? (formOf(outer) === 'compact' ? 'outline' : formOf(outer)) : flag(el, 'outline', false) ? 'outline' : 'tabular'

  const axisField = (i: number): PivotAxisField => {
    const f = pivotFields[i] ?? damaged('a field is missing')
    const out: PivotAxisField = { field: names[i] }
    const name = str(f, 'name')
    if (name !== undefined && name !== names[i]) out.name = name
    const items = itemsOf[i]
    const sort = attr(f, 'sortType')
    if (sort === 'ascending' || sort === 'descending') out.sort = sort === 'ascending' ? 'asc' : 'desc'
    const scope = kid(kid(f, 'autoSortScope'), 'pivotArea')
    if (scope) {
      const refs = kidsNamed(kid(scope, 'references'), 'reference')
      const value = refs.find((r) => attr(r, 'field') === VALUES_REF)
      const at = refs.filter((r) => r !== value).map((r) => itemsOf[num(r, 'field') ?? -1]?.[num(elementsOf(r)[0], 'v') ?? -1]?.item.label)
      if (at.some((x) => x === undefined)) unsupported('it is sorted by values in a way this app does not know')
      out.sortByValue = { value: num(elementsOf(value)[0], 'v') ?? 0, order: sort === 'descending' ? 'desc' : 'asc', ...(at.length ? { at: at as string[] } : {}) }
      delete out.sort
    } else if (!out.sort && items.length) {
      // No sort type: a manual order, which often is the natural one.
      const natural = orderedItems(data[i], {}, true).filter((c) => items.some((x) => x.item === data[i].items[c])).map((c) => data[i].items[c])
      if (natural.some((x, k) => x !== items[k].item)) out.order = items.map((x) => x.item.label)
    }
    const hidden = items.filter((x) => flag(x.el, 'h', false)).map((x) => x.item.label)
    if (hidden.length) out.hidden = hidden
    const collapsed = items.filter((x) => !flag(x.el, 'sd', true)).map((x) => x.item.label)
    if (collapsed.length) out.collapsed = collapsed
    const captions = items.flatMap((x) => (str(x.el, 'n') !== undefined ? [[x.item.label, str(x.el, 'n')!]] : []))
    if (captions.length) out.captions = Object.fromEntries(captions)
    const fns = AGG_NAMES.filter((a) => flag(f, AGGS[a].attr, false))
    if (fns.length) out.subtotalFns = fns
    else if (!flag(f, 'defaultSubtotal', true)) out.subtotals = false
    if (formOf(f) !== layout) out.layout = formOf(f)
    if (flag(f, 'showAll', true)) out.showEmpty = true
    if (flag(f, 'insertBlankRow', false)) out.blankRow = true
    if (kidsNamed(kid(f, 'extLst'), 'ext').flatMap(elementsOf).some((x) => flag(x, 'fillDownLabels', false))) out.repeatLabels = true
    return out
  }
  const placed = new Map<number, PivotAxisField>()
  const axis = (idx: number[]) => idx.filter((i) => i !== VALUES).map((i) => { const f = axisField(i); placed.set(i, f); return f })
  const rows = axis(rowIdx)
  const cols = axis(colIdx)
  const last = (list: PivotAxisField[]) => list[list.length - 1]
  for (const f of [last(rows), last(cols)]) if (f?.subtotalFns) unsupported('its innermost field has custom subtotals')
  const pages = kidsNamed(kid(el, 'pageFields'), 'pageField').map((p) => {
    const i = num(p, 'fld') ?? 0
    const f = axisField(i)
    placed.set(i, f)
    const at = num(p, 'item')
    const chosen = at === undefined ? undefined : itemsOf[i][at]?.item.label
    const selected = chosen !== undefined ? [chosen] : f.hidden?.length ? itemsOf[i].map((x) => x.item.label).filter((l) => !f.hidden!.includes(l)) : undefined
    return { field: f.field, ...(f.name ? { name: f.name } : {}), ...(selected ? { selected } : {}) }
  })

  // -- Filters -----------------------------------------------------------------
  const offReport = new Map<number, PivotAxisField>()
  const settings = (i: number) => {
    let f = placed.get(i) ?? offReport.get(i)
    if (!f) offReport.set(i, (f = { field: names[i] ?? damaged('a filter has no field') }))
    return f
  }
  pivotFields.forEach((_, i) => {
    if (placed.has(i)) return
    const hidden = itemsOf[i].filter((x) => flag(x.el, 'h', false)).map((x) => x.item.label)
    if (hidden.length) settings(i).hidden = hidden
  })
  for (const f of kidsNamed(kid(el, 'filters'), 'filter')) {
    const target = settings(num(f, 'fld') ?? 0)
    const { label, value } = readFilter(f, unsupported)
    if (label?.date && placed.has(num(f, 'fld') ?? 0) && rangeApart({ rows, cols, filters: pages, groups: cache.fields.flatMap((x) => (x.group ? [x.group] : [])) }, target.field)) {
      const i = num(f, 'fld') ?? 0
      offReport.set(i, { ...(offReport.get(i) ?? { field: target.field }), labelFilter: label })
    } else if (label) target.labelFilter = label
    if (value) target.valueFilter = value
  }

  // -- Options -------------------------------------------------------------------
  const options: PivotOptions = {}
  const set = <K extends keyof PivotOptions>(k: K, v: PivotOptions[K] | undefined) => { if (v !== undefined) options[k] = v }
  if (flag(el, 'showMissing', true)) set('emptyText', str(el, 'missingCaption'))
  else options.emptyText = '0'
  if (flag(el, 'showError', false)) options.errorText = str(el, 'errorCaption') ?? ''
  set('grandTotalCaption', str(el, 'grandTotalCaption'))
  set('rowCaption', str(el, 'rowHeaderCaption'))
  set('colCaption', str(el, 'colHeaderCaption'))
  if (!flag(el, 'showHeaders', true)) options.showHeaders = false
  if (!flag(el, 'showDrill', true)) options.showButtons = false
  if (!flag(el, 'enableDrill', true)) options.showDetails = false
  if (!flag(el, 'useAutoFormatting', false)) options.autofit = false
  if (!flag(el, 'preserveFormatting', true)) options.keepFormat = false
  if (flag(el, 'mergeItem', false)) options.mergeLabels = true
  if (flag(el, 'multipleFieldFilters', true)) options.multipleFilters = true
  const indent = num(el, 'indent')
  if (indent !== undefined && indent !== 0) options.indent = indent === 127 ? 0 : indent + 1
  if (num(el, 'pageWrap')) options.filterWrap = num(el, 'pageWrap')
  if (flag(el, 'pageOverThenDown', false)) options.filtersOver = true
  if (flag(cache.el, 'refreshOnLoad', false)) options.refreshOnOpen = true
  if (!flag(cache.el, 'saveData', true)) options.saveData = false
  const headerRows = num(loc, 'firstDataRow') ?? 1
  if (colIdx.length === 1 && colIdx[0] === VALUES && headerRows === 2) options.valuesRow = true
  const ext = kidsNamed(kid(el, 'extLst'), 'ext').find((e) => attr(e, 'uri') === EXT.table)
  set('altTitle', str(elementsOf(ext)[0], 'altText'))
  set('altText', str(elementsOf(ext)[0], 'altTextSummary'))

  const style = kid(el, 'pivotTableStyleInfo')
  const styleOptions = {
    ...(flag(style, 'showRowHeaders', false) ? {} : { rowHeaders: false }), ...(flag(style, 'showColHeaders', false) ? {} : { colHeaders: false }),
    ...(flag(style, 'showRowStripes', false) ? { rowStripes: true } : {}), ...(flag(style, 'showColStripes', false) ? { colStripes: true } : {})
  }

  const source = { ...findSource(wb, cache), fields: cache.fields.filter((f) => f.database).map((f) => f.name) }
  const groups = cache.fields.flatMap((f) => (f.group ? [f.group] : []))
  const calcFields = cache.fields.flatMap((f) => (!f.database && f.formula !== undefined ? [{ name: f.name, formula: f.formula }] : []))
  const valuesAt = [rowIdx.indexOf(VALUES), colIdx.indexOf(VALUES)]

  const def: PivotDef = {
    id: newId('pivot'),
    name: str(el, 'name') ?? 'PivotTable',
    source,
    location: { ...ref.start },
    rows, cols, values, filters: pages,
    layout,
    style: str(style, 'name') ?? '',
    cache: cachePart,
    native: { part }
  }
  // Subtotals: one setting for the report when its fields agree.
  const outerRows = rows.slice(0, -1)
  if ([...rows, ...cols].length && [...rows, ...cols].every((f) => f.subtotals === false)) {
    def.subtotals = 'none'
    for (const f of [...rows, ...cols]) delete f.subtotals
  } else {
    const below = rowIdx.filter((i) => i >= 0).slice(0, -1).map((i) => !flag(pivotFields[i], 'subtotalTop', true))
    if (below.length && below.every(Boolean)) def.subtotals = 'bottom'
    else outerRows.forEach((f, k) => { if (below[k]) f.subtotalAt = 'bottom' })
  }
  if (Object.keys(styleOptions).length) def.styleOptions = styleOptions
  if (values.length > 1) {
    const onRows = valuesAt[0] >= 0
    if (!onRows && valuesAt[1] < 0) damaged('several values without a Values field')
    if (onRows) def.valuesOn = 'rows'
    const at = onRows ? valuesAt[0] : valuesAt[1]
    if (at !== (onRows ? rows : cols).length) def.valuesAt = at
    if (onRows) {
      const own: PivotLayout = !flag(el, 'outlineData', false) ? 'tabular' : flag(el, 'compactData', true) ? 'compact' : 'outline'
      if (own !== layout) def.valuesLayout = own
    }
  } else if (valuesAt[0] >= 0 || valuesAt[1] >= 0) unsupported('its Values field stands alone')
  if (offReport.size) def.offReport = [...offReport.values()]
  if (groups.length) def.groups = groups
  if (calcFields.length) def.calcFields = calcFields
  if (cache.calcItems.length) def.calcItems = cache.calcItems
  // As in the model, `rowGrandTotals` is the total row at the bottom (Excel's menu says "for columns").
  if (!flag(el, 'rowGrandTotals', true)) def.rowGrandTotals = false
  if (!flag(el, 'colGrandTotals', true)) def.colGrandTotals = false
  if (Object.keys(options).length) def.options = options
  try {
    const headers = cache.fields.filter((f) => f.database).map((f) => f.name)
    for (const c of calcFields) compilePivotFormula(c.formula, calcFieldNames({ calcFields }, { headers, rows: [] }, c.name))
    for (const c of cache.calcItems) compilePivotFormula(c.formula, cache.fields.find((f) => f.name === c.field)!.items.map((x) => x.label), c.field)
  } catch (e) {
    if (!(e instanceof PivotError)) throw e
    unsupported('a calculated field or item uses a formula this app cannot read')
  }

  // -- Where everything stands ------------------------------------------------
  const pageRows = num(loc, 'rowPageCount') ?? 0
  const pageCols = num(loc, 'colPageCount') ?? 1
  if (pageRows && ref.start.row >= pageRows + 1) def.location = { row: ref.start.row - pageRows - 1, col: ref.start.col }
  const filterRows = def.location.row === ref.start.row ? 0 : pageRows + 1
  const labelCols = num(loc, 'firstDataCol') ?? 1
  const topTotals = (i: number) => flag(pivotFields[i], 'defaultSubtotal', true) && flag(pivotFields[i], 'subtotalTop', true) && formOf(pivotFields[i]) !== 'tabular' && !placed.get(i)?.subtotalFns
  const read = (list: string, idx: number[]): PivotLine[] => readLines(kidsNamed(kid(el, list), 'i'), idx, itemsOf, placed, topTotals, damaged)
  const rowLines = read('rowItems', rowIdx)
  const colLines = read('colItems', colIdx)
  const width = ref.end.col - ref.start.col + 1
  const height = ref.end.row - ref.start.row + 1
  const hasFields = rowIdx.length + colIdx.length + values.length > 0
  if (hasFields) {
    if (rowLines.length !== height - headerRows) damaged('rows do not match the location')
    if (values.length && colLines.length !== width - labelCols) damaged('columns do not match the location')
  }
  if (!values.length && !cols.length) colLines.length = 0
  const levels = (idx: number[]): PivotAxisInfo['levels'] => idx.map((i) => ({ field: i === VALUES ? null : placed.get(i)!, data: i === VALUES ? null : data[i], form: i === VALUES ? (def.valuesLayout ?? layout) : formOf(pivotFields[i]) }))
  const rowLevels = levels(rowIdx)
  const wrap = options.filterWrap || pages.length
  const over = !!options.filtersOver
  def.report = {
    filterRows,
    filterCells: pages.map((_, i) => (over ? [Math.floor(i / wrap), (i % wrap) * 3, i] : [i % wrap, Math.floor(i / wrap) * 3, i])),
    filterCols: filterRows ? pageCols * 3 - 1 : 0,
    headerRows, labelCols,
    levelCols: labelColumns(rowLevels.map((l) => l.form)),
    ...lineCodes(rowLines, colLines),
    rowLevels: axisIndexes(rowIdx), colLevels: axisIndexes(colIdx)
  }
  const body: RangeAddress = ref
  def.output = { start: { ...def.location }, end: { row: Math.min(MAX_ROWS - 1, body.end.row), col: Math.min(MAX_COLS - 1, Math.max(body.end.col, def.location.col + def.report.filterCols - 1)) } }
  def.cellIndex = indexCells(rowLines, colLines, rowLevels, levels(colIdx), values.length, filterRows + headerRows, labelCols)
  if (readOnly) def.readOnly = `This PivotTable can only be viewed: ${readOnly}.`
  return def
}

const axisIndexes = (idx: number[]) => { let k = 0; return idx.map((i) => (i === VALUES ? -1 : k++)) }

/** Column of each level's labels: compact fields share theirs with the next one. */
function labelColumns(forms: PivotLayout[]): number[] {
  let c = 0
  return forms.map((_, i) => (i === 0 || forms[i - 1] === 'compact' ? c : ++c))
}

const KIND: Record<PivotLine['kind'], string> = { item: 'i', group: 'g', closed: 'c', subtotal: 's', blank: 'b', grand: 't', only: 't' }
const letter = (n: number) => (n < 10 ? String(n) : String.fromCharCode(87 + n))
function lineCodes(rows: PivotLine[], cols: PivotLine[]): Pick<PivotReportMap, 'rows' | 'cols'> {
  const code = (lines: PivotLine[]) => lines.map((l) => KIND[l.kind] + letter(l.from) + letter(l.to)).join('')
  return { rows: code(rows), cols: code(cols) }
}

/** <rowItems> / <colItems>: each line repeats `r` items of the previous one and lists the rest. */
interface ItemEntry { el: El; item: PivotItem; code: number }
function readLines(list: El[], idx: number[], itemsOf: ItemEntry[][], placed: Map<number, PivotAxisField>, topTotals: (field: number) => boolean, damaged: (why: string) => never): PivotLine[] {
  /** Stands for the levels a closed group leaves out above the Values field. */
  const NONE = 1048832
  const out: PivotLine[] = []
  let prev: number[] = []
  if (!idx.length) return list.length ? [{ kind: 'only', path: [], value: -1, from: 0, to: 0, node: 0, totals: true }] : []
  let lastField = idx.length - 1
  while (lastField >= 0 && idx[lastField] === VALUES) lastField--
  const valuesLevel = idx.indexOf(VALUES)
  for (const i of list) {
    const t = attr(i, 't') ?? 'data'
    const r = num(i, 'r') ?? 0
    const xs = kidsNamed(i, 'x').map((x) => num(x, 'v') ?? 0)
    const value = valuesLevel >= 0 ? (num(i, 'i') ?? 0) : -1
    if (t === 'grand') { out.push({ kind: 'grand', path: [], value, from: 0, to: 0, node: 0, totals: true }); continue }
    const full = [...prev.slice(0, r), ...xs]
    const to = full.length - 1
    if (to < 0 || to >= idx.length) damaged('a line of the report does not fit its fields')
    full.forEach((v, k) => { if (v !== NONE && idx[k] !== VALUES && !itemsOf[idx[k]]?.[v]) damaged('a line of the report names a missing item') })
    const reached = valuesLevel >= 0 && valuesLevel <= to
    const path = full.flatMap((v, k) => (v === NONE || idx[k] === VALUES ? [] : [itemsOf[idx[k]][v].code]))
    const line: PivotLine = { kind: 'item', path, value: reached ? value : -1, from: Math.min(r, to), to, node: 0, totals: true }
    if (t === 'data') {
      prev = full
      const closed = idx[to] !== VALUES && to < lastField && !!placed.get(idx[to])?.collapsed?.includes(itemsOf[idx[to]][full[to]].item.label)
      // A line that stops before the last level is a group with its details below.
      if (to < idx.length - 1) line.kind = closed ? 'closed' : 'group'
      if (line.kind === 'group') line.totals = idx[to] !== VALUES && valuesLevel <= to && topTotals(idx[to])
    } else if (t === 'blank') line.kind = 'blank'
    else {
      line.kind = 'subtotal'
      line.from = to
      if (valuesLevel >= 0) line.value = value
      if (t !== 'default') line.fn = AGG_NAMES.find((a) => AGGS[a].item === t)
    }
    out.push(line)
  }
  return out
}

function indexCells(rows: PivotLine[], cols: PivotLine[], rowLevels: PivotAxisInfo['levels'], colLevels: PivotAxisInfo['levels'], nv: number, top: number, left: number): Record<string, [number, number]> {
  const index: Record<string, [number, number]> = {}
  if (!nv) return index
  const keyOf = (levels: PivotAxisInfo['levels']) => {
    const fields = levels.filter((l) => l.data)
    return (l: PivotLine) => pivotPathKey(l.path.map((code, k) => fields[k].data!.items[code].key))
  }
  const rowKey = keyOf(rowLevels)
  const colKeys = cols.map(keyOf(colLevels))
  rows.forEach((r, i) => {
    if (r.kind === 'blank' || (r.kind === 'group' && !r.totals)) return
    const rk = rowKey(r)
    cols.forEach((c, j) => {
      const v = Math.max(0, r.value, c.value)
      const key = pivotCellKey(v, rk, colKeys[j])
      if (!((r.fn || c.fn) && index[key])) index[key] = [top + i, left + j]
    })
  })
  return index
}

export const needsBaseField = (m: string) => ['difference', 'percentOf', 'percentDifference', 'runningTotal', 'percentRunningTotal', 'percentOfParentTotal', 'rankAscending', 'rankDescending'].includes(m)
export const needsBaseItem = (m: string) => ['difference', 'percentOf', 'percentDifference'].includes(m)

/** The source: a table, a defined name or a range of a sheet. */
function findSource(wb: Workbook, cache: CacheInfo): PivotDef['source'] {
  const none: PivotDef['source'] = { sheetId: '', range: { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }, broken: true }
  const s = cache.source
  if (!s) return none
  if (s.name) {
    const up = s.name.toUpperCase()
    for (const sheet of wb.sheets) for (const t of sheet.props.tables) if (t.name.toUpperCase() === up) return { sheetId: sheet.id, range: t.range, table: t.id }
    const found = resolvePivotSource(wb, { ...none, broken: undefined, name: s.name })
    return found.broken ? { ...none, name: s.name } : found
  }
  const sheet = s.sheet ? wb.getSheetByName(s.sheet) : undefined
  const range = parseRange(s.ref ?? '')
  return sheet && range ? { sheetId: sheet.id, range } : none
}
