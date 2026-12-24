/**
 * PivotTable definitions (stored on the destination sheet in SheetProps.pivots).
 * A pivot reads a source range whose first row holds field names, and writes its report as plain
 * cells starting at `location`. The definition is what makes those cells a pivot (refresh, the
 * PivotTable Fields pane, GETPIVOTDATA, xlsx round-trip via the Cellar metadata sidecar).
 */
import type { CellAddress, RangeAddress } from '../model/address'

export type PivotAggregation =
  | 'sum'
  | 'count'
  | 'average'
  | 'max'
  | 'min'
  | 'product'
  | 'countNumbers'
  | 'stdev'
  | 'stdevp'
  | 'var'
  | 'varp'

export type PivotShowAs =
  | 'normal'
  | 'percentOfGrandTotal'
  | 'percentOfColumnTotal'
  | 'percentOfRowTotal'
  | 'percentOfParentRowTotal'
  | 'percentOfParentColumnTotal'
  // These need a base field (and the first four, except the running totals, a base item).
  | 'percentOf'
  | 'difference'
  | 'percentDifference'
  | 'percentOfParentTotal'
  | 'runningTotal'
  | 'percentRunningTotal'
  | 'rankAscending'
  | 'rankDescending'
  | 'index'

/** How a row field is laid out: its own column or shared with the next field, group line or not. */
export type PivotLayout = 'compact' | 'outline' | 'tabular'

export type PivotFilterOp = 'equals' | 'notEquals' | 'greaterThan' | 'greaterThanOrEqual' | 'lessThan' | 'lessThanOrEqual' | 'between' | 'notBetween'

/** Label filter ("begins with", "between"...). Dates and numbers compare as numbers, text as text. */
export interface PivotLabelFilter {
  op: PivotFilterOp | 'beginsWith' | 'notBeginsWith' | 'endsWith' | 'notEndsWith' | 'contains' | 'notContains' | 'period'
  /** For 'period' the name of a moving period (see DATE_PERIODS): "thisMonth", "Q1"... */
  value: string | number
  value2?: string | number
  /** A date filter: the values are date serials. */
  date?: boolean
}

/** Value filter: keep the items whose total of a value field passes. */
export type PivotValueFilter =
  | { op: PivotFilterOp; by: number; value: number; value2?: number }
  /** Top / bottom N items, percent or sum. */
  | { op: 'top' | 'bottom'; by: number; value: number; unit: 'items' | 'percent' | 'sum' }

/** A field placed in Rows or Columns. */
export interface PivotAxisField {
  /** Source column header (matched case-insensitively). */
  field: string
  /** Label order; default ascending. */
  sort?: 'asc' | 'desc'
  /** Order items by a value field's totals (index into `values`), or by the values at the items `at` of the other axis. */
  sortByValue?: { value: number; order: 'asc' | 'desc'; at?: string[] }
  /** Item labels hidden by the field's filter (see pivotItemLabel). */
  hidden?: string[]
  /** Show subtotals for this field (outer fields only; default true). */
  subtotals?: boolean
  /** Custom name shown in the report. */
  name?: string
  /** Manual item order (labels); items not listed follow in ascending order. Wins over `sort`. */
  order?: string[]
  /** Groups shown without their details (labels). */
  collapsed?: string[]
  /** Renamed items: label -> shown text. */
  captions?: Record<string, string>
  /** Custom subtotal functions instead of the automatic one. */
  subtotalFns?: PivotAggregation[]
  /** Layout of this field when it differs from the report's. */
  layout?: PivotLayout
  /** Subtotals above or below the group when it differs from the report's. */
  subtotalAt?: 'top' | 'bottom'
  labelFilter?: PivotLabelFilter
  valueFilter?: PivotValueFilter
  /** Show items with no data. */
  showEmpty?: boolean
  /** A blank row after each item. */
  blankRow?: boolean
  /** Repeat the item label on every row (outline and tabular form). */
  repeatLabels?: boolean
}

export interface PivotValueField {
  field: string
  agg: PivotAggregation
  /** Custom name; default "Sum of Sales" etc. */
  name?: string
  showAs?: PivotShowAs
  /** Show Values As: the field compared along, and the item compared with. */
  baseField?: string
  baseItem?: { rel: 'previous' | 'next' } | { item: string }
  numberFormat?: string
}

/**
 * A field made by grouping another one. When `name` equals `base` the grouping replaces the source
 * field itself (numbers, and dates grouped by older Excel versions); otherwise it is an extra field.
 */
export type PivotGroupField =
  | {
      name: string
      base: string
      by: PivotDateUnit
      /** Date serials; missing = automatic (the first and last date of the data). */
      start?: number
      end?: number
      /** Days per group (by 'days' only). */
      step?: number
    }
  | { name: string; base: string; by: 'number'; start?: number; end?: number; step: number }
  /** Manual groups: base item labels per group; items in no group stay as they are. */
  | { name: string; base: string; by: 'items'; groups: { name: string; items: string[] }[] }

export type PivotDateUnit = 'seconds' | 'minutes' | 'hours' | 'days' | 'months' | 'quarters' | 'years'

/** A calculated field: the formula works on the sums of the fields it names. */
export interface PivotCalcField {
  name: string
  /** Without the leading "=". */
  formula: string
}

/** A calculated item of a field, e.g. Product: "Fruit" = Apple+Pear. Later items win at crossings. */
export interface PivotCalcItem {
  field: string
  name: string
  formula: string
}

/** PivotTable Options. Missing = Excel's default. */
export interface PivotOptions {
  /** Text for empty value cells (default: empty). */
  emptyText?: string
  /** Text for errors (default: the error). */
  errorText?: string
  grandTotalCaption?: string
  rowCaption?: string
  colCaption?: string
  /** Field captions and filter buttons. */
  showHeaders?: boolean
  /** Expand/collapse buttons. */
  showButtons?: boolean
  /** Autofit column widths on update. */
  autofit?: boolean
  /** Preserve cell formatting on update. */
  keepFormat?: boolean
  /** Compact form: indent per level. */
  indent?: number
  /** Report filters per column (or row, when `filtersOver`); 0 = all in one. */
  filterWrap?: number
  filtersOver?: boolean
  /** Several filters per field (label + value). */
  multipleFilters?: boolean
  /** Refresh data when opening the file. */
  refreshOnOpen?: boolean
  /** Save source data with the file. */
  saveData?: boolean
  /** Double-click shows details. */
  showDetails?: boolean
  /** Merge and centre cells with labels. */
  mergeLabels?: boolean
  /** An extra "Values" row above several value fields (older Excel files). */
  valuesRow?: boolean
  altTitle?: string
  altText?: string
}

export interface PivotStyleOptions {
  rowHeaders?: boolean
  colHeaders?: boolean
  rowStripes?: boolean
  colStripes?: boolean
}

/**
 * What each part of the last written report is, for painting the style, the buttons and hit tests
 * without computing the report again (the window holds only part of a big workbook).
 */
export interface PivotReportMap {
  /** Rows of the report filter area, including the blank row under it. */
  filterRows: number
  /** Filter label positions [row, col, field index in `filters`] relative to `location`. */
  filterCells: [number, number, number][]
  /** Columns the filter area covers (the report body can be narrower or wider). */
  filterCols: number
  headerRows: number
  /** Label columns; level -> column of its labels. */
  labelCols: number
  levelCols: number[]
  /**
   * Three characters per body row / value column: kind (i item, g open group, c closed group,
   * s subtotal, b blank row, t grand total), first and last level labelled there (0-9, a...).
   */
  rows: string
  cols: string
  /** Axis levels: index in `rows` / `cols`, -1 = Values. */
  rowLevels: number[]
  colLevels: number[]
}

/** A report filter (the Filters area): only rows whose item is selected are summarised. */
export interface PivotFilterField {
  field: string
  /** Custom name shown in the report. */
  name?: string
  /** Selected item labels; undefined = (All). */
  selected?: string[]
}

export interface PivotDef {
  id: string
  /** Workbook-unique name, e.g. "PivotTable1". */
  name: string
  /** Source data: sheet id + range including the header row (whole columns are clipped to used rows). */
  source: {
    sheetId: string
    range: RangeAddress
    /** The source range was deleted (rows/columns/sheet): refresh fails with "Reference isn't valid". */
    broken?: boolean
    /** The source is this table (id) or defined name; `range` is where it was at the last refresh. */
    table?: string
    name?: string
    /** Names of the columns at the last refresh, by position ('' = inserted since); see kept.ts. */
    fields?: string[]
  }
  /** Top-left cell of the report (report filters, when present, start here). */
  location: CellAddress
  rows: PivotAxisField[]
  cols: PivotAxisField[]
  values: PivotValueField[]
  filters: PivotFilterField[]
  /** 'compact' (Excel default: one indented label column), 'outline' or 'tabular' (one column per row field). */
  layout?: PivotLayout
  /** Subtotal placement for outer row fields. Compact defaults to 'top', tabular to 'bottom'. */
  subtotals?: 'top' | 'bottom' | 'none'
  /** Grand total row at the bottom (Excel: "On for Columns"); default true. */
  rowGrandTotals?: boolean
  /** Grand total column at the right (Excel: "On for Rows"); default true. */
  colGrandTotals?: boolean
  /** Recompute automatically when source cells change (Cellar extension; Excel refreshes on demand). */
  autoRefresh?: boolean
  /**
   * PivotTable style name ('' = none), painted over the report like a table style. Reports without
   * this property come from older versions, which wrote their look into the cells.
   */
  style?: string
  styleOptions?: PivotStyleOptions
  /** Where the Values field sits when there are several: axis and position (default: last column field). */
  valuesOn?: 'rows' | 'cols'
  valuesAt?: number
  /** Layout of the Values field on rows when it differs from the report's. */
  valuesLayout?: PivotLayout
  /** Filters on fields that are in no area of the report (set by slicers and timelines). */
  offReport?: PivotAxisField[]
  groups?: PivotGroupField[]
  calcFields?: PivotCalcField[]
  calcItems?: PivotCalcItem[]
  options?: PivotOptions
  /**
   * PivotTables with the same value share one cache: they refresh together and share groups and
   * calculated fields. For pivots read from a file this is the cache's part name.
   */
  cache?: string
  /** Read from this PivotTable part of the opened file; `edited` once the report was changed here; `copy`: on a duplicated sheet. */
  native?: { part: string; edited?: boolean; copy?: boolean }
  /** Why this PivotTable can only be looked at (it uses something the app cannot recompute). */
  readOnly?: string
  report?: PivotReportMap
  /** Area the last refresh wrote, so the next refresh can clear it. */
  output?: RangeAddress
  /**
   * Where each value cell of the last refresh sits, relative to `location`: key
   * `valueIndex|rowPathKey|colPathKey` (typed item keys, see pivotPathKey) -> [row, col].
   * GETPIVOTDATA reads the refreshed report through this, like Excel.
   */
  cellIndex?: Record<string, [number, number]>
}
