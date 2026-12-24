/** Schema of Claude's PivotTable tool (spread into the registry in schemas.ts). */
import { z } from 'zod'

const agg = z.enum(['sum', 'count', 'average', 'max', 'min', 'product', 'countNumbers', 'stdev', 'stdevp', 'var', 'varp'])
const showAs = z.enum([
  'normal', 'percentOfGrandTotal', 'percentOfColumnTotal', 'percentOfRowTotal', 'percentOfParentRowTotal', 'percentOfParentColumnTotal', 'percentOfParentTotal',
  'percentOf', 'difference', 'percentDifference', 'runningTotal', 'percentRunningTotal', 'rankAscending', 'rankDescending', 'index'
])
const layout = z.enum(['compact', 'outline', 'tabular'])
const compare = ['equals', 'notEquals', 'greaterThan', 'greaterThanOrEqual', 'lessThan', 'lessThanOrEqual', 'between', 'notBetween'] as const
const text = z.union([z.string(), z.number()])
const labelFilter = z.object({
  op: z.enum([...compare, 'beginsWith', 'notBeginsWith', 'endsWith', 'notEndsWith', 'contains', 'notContains', 'period']),
  value: text, value2: text.optional(), date: z.boolean().optional()
})
const valueFilter = z.union([
  z.object({ op: z.enum(['top', 'bottom']), by: z.number().int().min(0), value: z.number(), unit: z.enum(['items', 'percent', 'sum']).default('items') }),
  z.object({ op: z.enum(compare), by: z.number().int().min(0), value: z.number(), value2: z.number().optional() })
])
const fieldOptions = {
  name: z.string().optional(),
  sort: z.enum(['asc', 'desc']).optional(),
  sortByValue: z.object({ value: z.number().int().min(0), order: z.enum(['asc', 'desc']) }).optional(),
  order: z.array(z.string()).optional(),
  hidden: z.array(z.string()).optional(),
  collapsed: z.array(z.string()).optional(),
  captions: z.record(z.string(), z.string()).optional(),
  subtotals: z.boolean().optional(),
  subtotalFns: z.array(agg).optional(),
  subtotalAt: z.enum(['top', 'bottom']).optional(),
  layout: layout.optional(),
  labelFilter: labelFilter.optional(),
  valueFilter: valueFilter.optional(),
  showEmpty: z.boolean().optional(),
  blankRow: z.boolean().optional(),
  repeatLabels: z.boolean().optional()
}
const axis = z.array(z.union([z.string(), z.object({ field: z.string(), ...fieldOptions })]))
/** What Claude is told only once, for rows: elsewhere the description says it is the same, and it is checked all the same. */
const likeRows = z.array(z.unknown()).pipe(axis)
const value = z.union([z.string(), z.object({
  field: z.string(), agg: agg.optional(), name: z.string().optional(), showAs: showAs.optional(), baseField: z.string().optional(),
  baseItem: z.union([z.object({ rel: z.enum(['previous', 'next']) }), z.object({ item: z.string() })]).optional(), numberFormat: z.string().optional()
})])
const field = z.string()
const limit = z.union([z.number(), z.string()]).optional()
const edit = z.discriminatedUnion('op', [
  z.object({ op: z.literal('group'), field, units: z.array(z.enum(['seconds', 'minutes', 'hours', 'days', 'months', 'quarters', 'years'])).optional(), step: z.number().positive().optional(), start: limit, end: limit }),
  z.object({ op: z.literal('autoGroup'), field }),
  z.object({ op: z.literal('groupItems'), field, items: z.array(z.string()).min(1), name: z.string().optional() }),
  z.object({ op: z.literal('ungroup'), field, items: z.array(z.string()).optional() }),
  z.object({ op: z.literal('calcField'), name: z.string(), formula: z.string(), was: z.string().optional() }),
  z.object({ op: z.literal('removeCalcField'), name: z.string() }),
  z.object({ op: z.literal('calcItem'), field, name: z.string(), formula: z.string(), was: z.string().optional() }),
  z.object({ op: z.literal('removeCalcItem'), field, name: z.string() }),
  z.object({ op: z.literal('field'), field, patch: z.record(z.string(), z.unknown()).pipe(z.object(fieldOptions).strict()) }),
  z.object({ op: z.literal('expand'), field, open: z.boolean(), item: z.string().optional() }),
  z.object({ op: z.literal('moveItem'), field, item: z.string(), to: z.union([z.enum(['up', 'down', 'first', 'last']), z.object({ before: z.string() }), z.object({ after: z.string() })]) }),
  z.object({ op: z.literal('renameItem'), field, item: z.string(), text: z.string() }),
  z.object({ op: z.literal('hideItems'), field, items: z.array(z.string()).min(1), only: z.boolean().optional() }),
  z.object({ op: z.literal('clearFilters'), field: z.string().optional() })
])
const options = z.object({
  emptyText: z.string(), errorText: z.string(), grandTotalCaption: z.string(), rowCaption: z.string(), colCaption: z.string(), showHeaders: z.boolean(), showButtons: z.boolean(),
  autofit: z.boolean(), mergeLabels: z.boolean(), keepFormat: z.boolean(), indent: z.number().int().min(0).max(127), filterWrap: z.number().int().min(0).max(255), filtersOver: z.boolean(), multipleFilters: z.boolean(),
  refreshOnOpen: z.boolean(), saveData: z.boolean(), showDetails: z.boolean(), altTitle: z.string(), altText: z.string()
}).partial().strict()

export const pivotRegistry = {
  pivot_table: {
    description: `Excel PivotTables (saved as real PivotTables). Identify one by id or name. Actions: list; fields (its fields with their type; itemsOf = field names whose item labels you want); create (source = A1 range whose first row holds field names, a table name or a defined name; destination = "new" (new sheet, report at A3) or a top-left cell such as "Sheet2!F3"); update (replaces only the arrays/options given; source changes the data source); refresh; refresh_all; move (destination); details (cell = a value cell of the report; its source rows go to a new sheet); filter_pages (field = a report filter; one sheet per item); list_formulas; delete.
rows/cols: field names or {field,sort,sortByValue:{value:index into values,order},order (manual item order),hidden,collapsed,captions,labelFilter,valueFilter,subtotals,subtotalFns,layout,showEmpty,blankRow,repeatLabels,name}. labelFilter {op,value,value2}; for dates add date:true and ISO dates, or op "period" with thisMonth/lastYear/Q1/M3. valueFilter {op,by:value index,value,value2} or {op:"top"|"bottom",by,value,unit}. values: field names or {field,agg,showAs,baseField,baseItem,name,numberFormat} (default agg: sum for numbers, count otherwise; percentOf/difference/percentDifference need baseField + baseItem, running totals, ranks and percentOfParentTotal baseField). filters: field names or {field,selected:[items]}. valuesOn/valuesAt place several value fields on rows or columns.
edits (create and update, applied in order after the rest): group (dates: units, numbers: step/start/end; a field in the report is replaced by its groups, named e.g. "Months (Date)", "Years (Date)"), autoGroup, groupItems, ungroup, calcField (formula on summed fields, e.g. =Profit/Sales; list its name in values too), calcItem (e.g. field Product, =Apple+Pear), remove…, field (patch: options of one row/column field, as in rows), expand, moveItem, renameItem, hideItems (only:true keeps just these), clearFilters.
style: PivotStyleLight1-28, PivotStyleMedium1-28, PivotStyleDark1-28 or null. rowGrandTotals = total row at the bottom, colGrandTotals = total column at the right. PivotTables marked readOnly cannot be changed. Distinct count is not available. The report is written into cells (delete clears them); nothing overwrites cells holding data unless overwrite is true (the user is asked to approve that).`,
    schema: z.object({
      action: z.enum(['create', 'update', 'refresh', 'refresh_all', 'delete', 'list', 'fields', 'move', 'details', 'filter_pages', 'list_formulas']),
      id: z.string().optional(), name: z.string().optional(), newName: z.string().optional(), source: z.string().optional(), destination: z.string().optional(),
      rows: axis.optional(), cols: likeRows.describe('As rows').optional(), values: z.array(value).optional(),
      filters: z.array(z.union([z.string(), z.object({ field: z.string(), selected: z.array(z.string()).optional() })])).optional(),
      layout: layout.optional(), subtotals: z.enum(['top', 'bottom', 'none']).optional(), rowGrandTotals: z.boolean().optional(), colGrandTotals: z.boolean().optional(), autoRefresh: z.boolean().optional(),
      valuesOn: z.enum(['rows', 'cols']).optional(), valuesAt: z.number().int().min(0).optional(),
      style: z.string().nullable().optional(), styleOptions: z.object({ rowHeaders: z.boolean(), colHeaders: z.boolean(), rowStripes: z.boolean(), colStripes: z.boolean() }).partial().strict().optional(),
      options: options.optional(), edits: z.array(edit).max(50).optional(),
      itemsOf: z.array(z.string()).optional(), cell: z.string().optional(), field: z.string().optional(), overwrite: z.boolean().default(false)
    })
  }
}
