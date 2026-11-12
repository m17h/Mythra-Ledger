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

/** A field placed in Rows or Columns. */
export interface PivotAxisField {
  /** Source column header (matched case-insensitively). */
  field: string
  /** Label order; default ascending. */
  sort?: 'asc' | 'desc'
  /** Order items by a value field's totals instead of by label (index into `values`). */
  sortByValue?: { value: number; order: 'asc' | 'desc' }
  /** Item labels hidden by the field's filter (see pivotItemLabel). */
  hidden?: string[]
  /** Show subtotals for this field (outer fields only; default true). */
  subtotals?: boolean
}

export interface PivotValueField {
  field: string
  agg: PivotAggregation
  /** Custom name; default "Sum of Sales" etc. */
  name?: string
  showAs?: PivotShowAs
  numberFormat?: string
}

/** A report filter (the Filters area): only rows whose item is selected are summarised. */
export interface PivotFilterField {
  field: string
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
  }
  /** Top-left cell of the report (report filters, when present, start here). */
  location: CellAddress
  rows: PivotAxisField[]
  cols: PivotAxisField[]
  values: PivotValueField[]
  filters: PivotFilterField[]
  /** 'compact' (Excel default: one indented label column) or 'tabular' (one column per row field). */
  layout?: 'compact' | 'tabular'
  /** Subtotal placement for outer row fields. Compact defaults to 'top', tabular to 'bottom'. */
  subtotals?: 'top' | 'bottom' | 'none'
  /** Grand total row at the bottom (Excel: "On for Columns"); default true. */
  rowGrandTotals?: boolean
  /** Grand total column at the right (Excel: "On for Rows"); default true. */
  colGrandTotals?: boolean
  /** Recompute automatically when source cells change (Cellar extension; Excel refreshes on demand). */
  autoRefresh?: boolean
  /** Area the last refresh wrote, so the next refresh can clear it. */
  output?: RangeAddress
  /**
   * Where each value cell of the last refresh sits, relative to `location`: key
   * `valueIndex|rowPathKey|colPathKey` (typed item keys, see pivotPathKey) -> [row, col].
   * GETPIVOTDATA reads the refreshed report through this, like Excel.
   */
  cellIndex?: Record<string, [number, number]>
}
