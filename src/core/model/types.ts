import type { QueryDef } from '../query/types'
import type { SavedAction } from '../actions/types'
import type { CellAddress, RangeAddress } from './address'
import type { PivotDef } from '../pivot/types'
import type { WorkbookTheme } from './theme'
import type { ChartOptions, SeriesOptions } from '../charts/types'
import type { ObjectAnchor, ObjectProps, ShapeDef, ShapeEffects, ShapeGeom, ShapeLine, Turned } from '../shapes/types'
import type { SlicerCache, SlicerStyle } from '../slicers/types'
import type { CustomTableStyle } from './tableStyles'

// ---------------------------------------------------------------------------
// Values
// ---------------------------------------------------------------------------

export type ErrorCode =
  | '#NULL!'
  | '#DIV/0!'
  | '#VALUE!'
  | '#REF!'
  | '#NAME?'
  | '#NUM!'
  | '#N/A'
  | '#SPILL!'
  | '#CALC!'
  | '#GETTING_DATA'
  /** Connected-service errors (STOCKHISTORY, IMAGE, COPILOT, ...). */
  | '#CONNECT!'
  | '#BLOCKED!'
  | '#BUSY!'

export interface ErrorValue {
  type: 'error'
  code: ErrorCode
  message?: string
  /**
   * The cell holds a picture (IMAGE). In a file such a cell is the error #VALUE! with a rich value
   * beside it, and anything that calculates with it gets that error: so it is one here, but for
   * what knows about pictures (`pictureOf`).
   */
  picture?: CellPicture
  /**
   * The cell holds a value of a linked data type (a stock, a place) or another rich value of the
   * opened file this app only shows. Like a picture it is this error only for calculations.
   */
  data?: RichData
}

/** A rich value of the opened file, by its number there (`Workbook.preserved.rich`), and what its cell shows. */
export interface RichData { vm: number; text: string }

/** How IMAGE fits a picture into its cell: 0 whole picture, 1 fill the cell, 2 its own size, 3 the given size. */
export interface CellPicture {
  /** Its address; the bytes are in `Workbook.online.pictures`. */
  src: string
  alt?: string
  sizing: 0 | 1 | 2 | 3
  /** In pixels, for sizing 3 (one of them may be missing). */
  height?: number
  width?: number
}

/**
 * A scalar cell value. Dates/times are stored as Excel serial numbers (1900 date
 * system, including the Lotus 1900-02-29 bug) and displayed via number formats.
 */
export type CellValue = number | string | boolean | null | ErrorValue

export function isError(v: unknown): v is ErrorValue {
  return typeof v === 'object' && v !== null && (v as ErrorValue).type === 'error'
}

export const pictureOf = (v: unknown): CellPicture | undefined => (isError(v) ? v.picture : undefined)

export const pictureValue = (picture: CellPicture): ErrorValue => ({ type: 'error', code: '#VALUE!', picture })

export const dataValue = (data: RichData): ErrorValue => ({ type: 'error', code: '#VALUE!', data })

/** Text of an error; of a picture its alternative text (as in Excel's CSV files), of a data type its name. */
export const shownError = (v: ErrorValue): string => (v.picture ? v.picture.alt || 'Picture' : v.data ? v.data.text : v.code)

/** An error, picture or data type as one string (tiles, blocks of a save), and back. */
export const errorText = (v: ErrorValue): string => (v.picture || v.data ? `${v.code}\u0001${JSON.stringify(v.picture ?? v.data)}` : v.code)
export function errorFromText(text: string): ErrorValue {
  const at = text.indexOf('\u0001')
  if (at < 0) return { type: 'error', code: text as ErrorCode }
  const code = text.slice(0, at) as ErrorCode, rich = JSON.parse(text.slice(at + 1)) as CellPicture | RichData
  return 'vm' in rich ? { type: 'error', code, data: rich } : { type: 'error', code, picture: rich }
}
export const sameError = (a: ErrorValue, b: ErrorValue): boolean => a.code === b.code && ((a.picture === b.picture && a.data === b.data) || errorText(a) === errorText(b))

export function makeError(code: ErrorCode, message?: string): ErrorValue {
  return message ? { type: 'error', code, message } : { type: 'error', code }
}

// ---------------------------------------------------------------------------
// Cells
// ---------------------------------------------------------------------------

export interface Cell {
  /** Literal value, or the last computed result when `formula` is set. */
  value: CellValue
  /** Formula text WITHOUT the leading "=", e.g. "SUM(A1:A3)". */
  formula?: string
  /** Formula is a legacy array (CSE) formula covering `arrayRange`. */
  arrayRange?: RangeAddress
  /** Set by the engine on cells that display part of a dynamic-array spill. */
  spillParent?: CellAddress
  /** Interned style id; 0 / undefined = default style. */
  styleId?: number
}

/** Snapshot of a cell's user-owned state (what undo/redo restores). */
export interface CellData {
  value: CellValue
  formula?: string
  arrayRange?: RangeAddress
  styleId?: number
}

// ---------------------------------------------------------------------------
// Styles
// ---------------------------------------------------------------------------

export type BorderStyle =
  | 'thin'
  | 'medium'
  | 'thick'
  | 'dashed'
  | 'dotted'
  | 'double'
  | 'hair'
  | 'mediumDashed'
  | 'dashDot'
  | 'mediumDashDot'
  | 'dashDotDot'
  | 'mediumDashDotDot'
  | 'slantDashDot'

/**
 * Colours are strings: "#RRGGBB", or a theme colour such as "theme:accent1:0.4" (see model/theme.ts,
 * whose `resolveColor` turns either into the colour to draw).
 */
export interface BorderEdge {
  style: BorderStyle
  color?: string
}

export interface FontStyle {
  name?: string
  /** The theme's body (minor) or headings (major) font. Used when `name` is absent; follows the theme. */
  scheme?: 'minor' | 'major'
  size?: number
  bold?: boolean
  italic?: boolean
  underline?: 'single' | 'double' | 'singleAccounting' | 'doubleAccounting'
  strike?: boolean
  color?: string
  vertAlign?: 'superscript' | 'subscript'
}

export interface GradientStop { position: number; color: string }
/**
 * `linear`: `degree` clockwise from left-to-right. `path`: from an inner rectangle to the edges; its sides are
 * fractions of the cell counted from the left and top (all 0: the top left corner, all 0.5: the centre).
 */
export type GradientFill =
  | { type: 'linear'; degree?: number; stops: readonly GradientStop[] }
  | { type: 'path'; left?: number; right?: number; top?: number; bottom?: number; stops: readonly GradientStop[] }

export interface FillStyle {
  /** Colour of a solid fill; with a `pattern`, the colour of its lines (as in the file: fgColor). */
  color?: string
  /** OOXML pattern type ("darkGrid" ...); absent or "solid" = plain. */
  pattern?: string
  /** What shows between the lines of a pattern (bgColor). */
  patternColor?: string
  /** A gradient instead of `color` and `pattern`. */
  gradient?: GradientFill
}

export interface AlignmentStyle {
  horizontal?: 'general' | 'left' | 'center' | 'right' | 'fill' | 'justify' | 'centerContinuous' | 'distributed'
  vertical?: 'top' | 'middle' | 'bottom' | 'justify' | 'distributed'
  wrapText?: boolean
  shrinkToFit?: boolean
  indent?: number
  /** degrees, -90..90, or 255 for vertical text */
  textRotation?: number
}

export interface CellStyle {
  font?: FontStyle
  fill?: FillStyle
  border?: {
    top?: BorderEdge; right?: BorderEdge; bottom?: BorderEdge; left?: BorderEdge
    /** Drawn from corner to corner: upwards (/) and/or downwards (\\); without either flag, upwards. */
    diagonal?: BorderEdge
    diagonalUp?: boolean
    diagonalDown?: boolean
  }
  alignment?: AlignmentStyle
  /** Excel number format code, e.g. "0.00", "#,##0", "m/d/yyyy", "0%". Default "General". */
  numberFormat?: string
  protection?: { locked?: boolean; hidden?: boolean }
  /** Name of the cell style (Good, Heading 1 ...) the formatting came from; absent = Normal. See model/cellStyles.ts. */
  named?: string
  /** Formatting of parts of the cell's text; see model/richText.ts. */
  rich?: RichText
  /** TRUE and FALSE show as a checkbox that a click or the space bar turns (Insert > Checkbox). */
  checkbox?: true
  /**
   * What the opened file says about this formatting beyond the fields above (character sets, indexed
   * colours, reading order ...). Written back for every part above that still has the value it had at
   * import; opaque to everything but io/preserve/styles.ts.
   */
  native?: NativeStyle
}

/** A piece of text from `at` up to the next run. Without a font it looks like the cell. */
export interface RichRun {
  at: number
  /** The whole font of the run (not a difference to the cell's). */
  font?: FontStyle
  /** Run properties of the file the model does not know (XML). */
  extra?: string
}
/**
 * Runs of a cell's text. They live in the cell's style, so a cell without them costs nothing and
 * whatever moves a style moves them. Valid only for the text they were made for (`of`).
 */
export interface RichText {
  /** Fingerprint of the text. */
  of: string
  runs: readonly RichRun[]
  /** Phonetic guides of the file (XML), written back while the text is unchanged. */
  phonetic?: string
}

/** `raw`: XML in the file; `was`: what our writer had made of the same part at import. */
export interface NativePart { raw: string; was: string }
export interface NativeStyle {
  font?: NativePart
  fill?: NativePart
  border?: NativePart
  align?: NativePart
  /** Further <xf> attributes, e.g. quotePrefix="1". */
  xf?: string
  /** Built-in number format we have no code for. */
  numFmtId?: number
  /** <ext> elements of the <xf> (XML), without a checkbox's. */
  ext?: string
}

// ---------------------------------------------------------------------------
// Sheet-level features
// ---------------------------------------------------------------------------

export interface FreezePanes {
  /** Number of frozen rows at the top / cols at the left. */
  rows: number
  cols: number
}

/**
 * Split panes: up to four that scroll on their own (never together with `freeze`). `x`, `y`: size of
 * the upper left pane with its headings, in screen pixels at the sheet's zoom, as Excel stores it.
 * `to`: the first cell of the lower right pane when the window was split.
 */
export interface SplitPanes {
  x?: number
  y?: number
  to?: CellAddress
}

export type ConditionalFormatRule =
  | {
      type: 'cellIs'
      operator: 'greaterThan' | 'lessThan' | 'between' | 'notBetween' | 'equal' | 'notEqual' | 'greaterThanOrEqual' | 'lessThanOrEqual'
      /** Formulas/values without leading "=" */
      values: string[]
      style: CellStyle
    }
  | { type: 'expression'; formula: string; style: CellStyle }
  | { type: 'containsText'; operator: 'contains' | 'notContains' | 'beginsWith' | 'endsWith'; text: string; style: CellStyle }
  | { type: 'top10'; rank: number; percent?: boolean; bottom?: boolean; style: CellStyle }
  | { type: 'aboveAverage'; below?: boolean; style: CellStyle }
  | { type: 'duplicateValues'; unique?: boolean; style: CellStyle }
  | { type: 'blanks'; not?: boolean; style: CellStyle }
  | { type: 'colorScale'; colors: string[]; /** 'min' | 'max' | 'percentile:50' | 'num:10' */ stops: string[] }
  | { type: 'dataBar'; color: string; gradient?: boolean }
  | { type: 'iconSet'; iconSet: string; reverse?: boolean; showValue?: boolean }

export interface ConditionalFormat {
  id: string
  ranges: RangeAddress[]
  rules: ConditionalFormatRule[]
  /** Lower number = higher priority. */
  priority: number
  stopIfTrue?: boolean
}

export interface DataValidation {
  id: string
  ranges: RangeAddress[]
  type: 'any' | 'whole' | 'decimal' | 'list' | 'date' | 'time' | 'textLength' | 'custom'
  operator?: 'between' | 'notBetween' | 'equal' | 'notEqual' | 'greaterThan' | 'lessThan' | 'greaterThanOrEqual' | 'lessThanOrEqual'
  /** Formulas / literal values. For 'list' a single entry like "Yes,No" or a range formula "$A$1:$A$5". */
  formulas: string[]
  allowBlank?: boolean
  showDropdown?: boolean
  errorTitle?: string
  errorMessage?: string
  errorStyle?: 'stop' | 'warning' | 'information'
  /** False: invalid entries are accepted without a word (default: they get the error alert). */
  showErrorAlert?: boolean
  promptTitle?: string
  prompt?: string
}

export interface CommentPost {
  author?: string
  text: string
  /** When it was written (ISO 8601, UTC). */
  date?: string
  /** GUID in braces. */
  id?: string
  /** Id of the author among the persons of the opened file. */
  person?: string
  /** What the file says beyond this, such as who is mentioned (XML); goes when the text is changed. */
  extra?: string
}
/** A note's box in px at zoom 1: `dx` from the right edge of its cell, `dy` from the top. */
export interface NoteBox { dx: number; dy: number; w: number; h: number }
/** With an `id`: a comment people reply to and resolve. Without one: a note. See core/comments. */
export interface Comment extends CommentPost {
  replies?: CommentPost[]
  /** Comments: resolved. */
  done?: true
  /** Notes: formatting inside the text, box (default: beside the cell), always shown, colour (#RRGGBB). */
  rich?: RichText
  box?: NoteBox
  visible?: true
  fill?: string
}

export interface Hyperlink {
  /** External URL or internal reference like "#Sheet2!A1" */
  target: string
  tooltip?: string
}

/** An icon of a conditional-format icon set; `id` 0 is the lowest. Without `id`: cells without an icon. */
export interface IconRef {
  set: string
  id?: number
}

export interface SortKey {
  /** Column index (absolute, 0-based) to sort by; the row index when sorting left to right. */
  col: number
  /** Largest first. For colours and icons: the chosen look goes to the bottom instead of the top. */
  descending?: boolean
  /** What is compared (default: the values). Colours are the displayed ones, conditional formats included. */
  by?: 'value' | 'cellColor' | 'fontColor' | 'icon'
  /** The colour to bring on top; absent = no fill / automatic font colour. */
  color?: string
  icon?: IconRef
  /** Comma-separated custom order, e.g. "High,Medium,Low". */
  customList?: string
}

/** A year, month, day (or a time of a day) ticked in a filter's date tree. Month is 1-based. */
export interface DateGroup {
  year: number
  month?: number
  day?: number
  hour?: number
  minute?: number
  second?: number
}

/** Criteria of one filter column. `values` and `dateGroups` add up; every other kind stands alone. */
export interface ColumnFilter {
  /** Displayed texts to keep ('' = blanks). */
  values?: CellValue[]
  dateGroups?: DateGroup[]
  custom?: { operator: string; value: string }[]
  top10?: { top: boolean; percent: boolean; value: number }
  /** Displayed colour; `color` absent = no fill / automatic font colour. */
  color?: { by: 'cell' | 'font'; color?: string }
  icon?: IconRef
  /** OOXML dynamic filter (today, thisMonth, Q1, M1, aboveAverage, ...) with the bounds used last. */
  dynamic?: { type: string; value?: number; maxValue?: number }
}

export interface AutoFilter {
  range: RangeAddress
  /** Per absolute column index. */
  columns: Record<number, ColumnFilter>
  sort?: SortKey[]
  sortCaseSensitive?: boolean
}

/** The last sort of a plain range (Excel offers it again in the Sort dialog). `range` includes a header row. */
export interface SortState {
  range: RangeAddress
  keys: SortKey[]
  caseSensitive?: boolean
  /** Columns were sorted; `col` of the keys is then a row index. */
  leftToRight?: boolean
}

/** Background error checks switched off for cells (Excel's Ignore Error); names as in the file format. */
export type ErrorCheck =
  | 'evalError'
  | 'twoDigitTextYear'
  | 'numberStoredAsText'
  | 'formula'
  | 'formulaRange'
  | 'unlockedFormula'
  | 'emptyCellReference'
  | 'listDataValidation'
  | 'calculatedColumn'

export interface IgnoredError {
  ranges: RangeAddress[]
  checks: ErrorCheck[]
}

export interface TableDef {
  id: string
  /** Workbook-unique table name, e.g. "Table1" */
  name: string
  range: RangeAddress
  /**
   * `totalsFunction`: OOXML name (sum, average, count, countNums, max, min, stdDev, var, custom, none);
   * `totalsFormula`: the formula of a 'custom' one; `totalsLabel`: text in the totals cell instead.
   */
  columns: { name: string; totalsFunction?: string; totalsFormula?: string; totalsLabel?: string; calculatedFormula?: string; /** The column of the query that fills it; absent for the user's own. */ query?: string; /** Set once a slicer filters the column: it stays with it when the column is renamed or moved. */ id?: string }[]
  headerRow: boolean
  totalsRow: boolean
  styleName?: string
  showBandedRows?: boolean
  showBandedColumns?: boolean
  showFirstColumn?: boolean
  showLastColumn?: boolean
  /** Filter buttons in the header row. Absent = shown (when there is a header row). */
  filterButton?: boolean
  /** The table's own AutoFilter criteria. Columns are offsets from the table's first column (the file's colId). */
  filter?: { columns: AutoFilter['columns']; sort?: SortKey[]; sortCaseSensitive?: boolean }
}

export type ChartType =
  | 'column'
  | 'bar'
  | 'line'
  | 'area'
  | 'pie'
  | 'doughnut'
  | 'scatter'
  | 'bubble'
  | 'radar'
  | 'stock'
  | 'combo'
  | 'pieOfPie'
  | 'barOfPie'
  | 'surface'
  | 'histogram'
  | 'pareto'
  | 'boxWhisker'
  | 'waterfall'
  | 'treemap'
  | 'sunburst'
  | 'funnel'
  /** Only from files: shown as its title and data. */
  | 'map'

export interface ChartSeries extends SeriesOptions {
  name?: string
  /** Formula references without "=", e.g. "Sheet1!$B$2:$B$10" */
  values: string
  categories?: string
  /** For scatter/bubble */
  xValues?: string
  sizes?: string
  color?: string
  chartType?: ChartType
  secondaryAxis?: boolean
}

export interface ChartDef extends ChartOptions, ObjectProps {
  id: string
  type: ChartType
  title?: string
  series: ChartSeries[]
  /** Anchor in cell coordinates (top-left & bottom-right cell plus pixel offsets). */
  anchor: ObjectAnchor
  stacked?: 'none' | 'stacked' | 'percent'
  legend?: 'right' | 'left' | 'top' | 'bottom' | 'none'
  xAxisTitle?: string
  yAxisTitle?: string
  style?: Record<string, unknown>
  /** Show value labels on points/bars/slices. */
  dataLabels?: boolean
  /** Major gridlines on the value axis (default on). */
  gridlines?: boolean
  /** Colour palette id (see core/charts/palette.ts); default Office colourful. */
  palette?: string
}

export interface ImageDef extends ObjectProps, Turned, ShapeEffects {
  id: string
  /** data URL */
  src: string
  anchor: ObjectAnchor
  /** Parts cut off at the left, top, right and bottom, as shares of the whole picture. */
  crop?: [number, number, number, number]
  /** Outline the picture is cut to; absent = its rectangle. */
  geom?: ShapeGeom
  line?: ShapeLine
  transparency?: number
  /** A linked picture: it shows these cells ("Sheet1!$A$1:$C$5") as they are now. */
  source?: string
}

export type SparklineType = 'line' | 'column' | 'winLoss'

/** Excel sparkline group (x14:sparklineGroup): sparklines sharing type and formatting. */
export interface SparklineGroup {
  id: string
  type: SparklineType
  /** One sparkline per location cell; `source` is a reference without "=", e.g. "Sheet1!A2:L2". */
  sparklines: { location: CellAddress; source: string }[]
  color?: string
  negativeColor?: string
  markerColor?: string
  highColor?: string
  lowColor?: string
  firstColor?: string
  lastColor?: string
  markers?: boolean
  highPoint?: boolean
  lowPoint?: boolean
  firstPoint?: boolean
  lastPoint?: boolean
  negativePoints?: boolean
  /** Horizontal axis line at zero. */
  showAxis?: boolean
  /** Line weight in points (default 0.75). */
  lineWeight?: number
  /** Vertical axis scaling: per sparkline, shared by the group, or a custom value. */
  minAxis?: 'individual' | 'group' | number
  maxAxis?: 'individual' | 'group' | number
  displayEmptyCellsAs?: 'gap' | 'zero' | 'span'
  rightToLeft?: boolean
}

/**
 * What a file keeps of a password: enough to check one, never the password. Kept exactly as in the
 * file until the user changes it. `legacy` is Excel 2010's 16-bit hash (4 hex digits).
 */
export type PasswordCheck =
  | { algorithm: string; hash: string; salt?: string; spin?: number; /** 16-bit hash a file holds besides. */ also?: string }
  | { legacy: string }

/** Review > Protect Sheet. `allow...`: what may still be done; absent = not allowed (selecting: allowed). */
export interface SheetProtection {
  enabled: boolean
  password?: PasswordCheck
  allowSelectLockedCells?: boolean
  allowSelectUnlockedCells?: boolean
  allowFormatCells?: boolean
  allowFormatColumns?: boolean
  allowFormatRows?: boolean
  allowInsertColumns?: boolean
  allowInsertRows?: boolean
  allowInsertHyperlinks?: boolean
  allowDeleteColumns?: boolean
  allowDeleteRows?: boolean
  allowSort?: boolean
  allowAutoFilter?: boolean
  allowPivotTables?: boolean
  allowEditObjects?: boolean
  allowEditScenarios?: boolean
  /** The hash as older versions of the app stored it (also in files they wrote); `password` replaces it. */
  passwordHash?: string
}

/** Review > Allow Edit Ranges: cells that may be edited while the sheet is protected. */
export interface ProtectedRange {
  id: string
  name: string
  ranges: RangeAddress[]
  /** Asked for once per session; without one everybody may edit the cells. */
  password?: PasswordCheck
  /** Windows permissions of the file (SDDL), written back; not evaluated here. */
  securityDescriptor?: string
}

/** Review > Protect Workbook: sheets cannot be added, deleted, renamed, moved, hidden or unhidden. */
export interface WorkbookProtection {
  structure: boolean
  windows?: boolean
  password?: PasswordCheck
  /** Further attributes of the file (shared workbooks), written back as they are. */
  extra?: Record<string, string>
}

/** Save options that only matter when the file is opened. */
export interface FileSharing {
  readOnlyRecommended?: boolean
  /** Needed to save over the file; anybody can open it read-only. */
  password?: PasswordCheck
  userName?: string
}

export interface PrintSettings {
  orientation?: 'portrait' | 'landscape'
  paperSize?: string
  fitToWidth?: number
  fitToHeight?: number
  scale?: number
  margins?: { top: number; bottom: number; left: number; right: number; header: number; footer: number }
  printArea?: RangeAddress
  /** Further areas of a multi-area print range (each prints on its own pages, after `printArea`). */
  extraPrintAreas?: RangeAddress[]
  printTitlesRows?: [number, number]
  printTitlesCols?: [number, number]
  header?: string
  footer?: string
  gridlines?: boolean
  /** Print row numbers and column letters (Excel "Headings"). */
  headings?: boolean
  centerHorizontally?: boolean
  centerVertically?: boolean
  /** Number of the first page (&P); undefined = 1 / automatic. */
  firstPageNumber?: number
  pageOrder?: 'downThenOver' | 'overThenDown'
  blackAndWhite?: boolean
  /** Where comments and notes print; absent: nowhere. As displayed: only notes in view. */
  comments?: 'atEnd' | 'asDisplayed'
  /** Manual page breaks: 0-based index of the first row / column of each new page. */
  rowBreaks?: number[]
  colBreaks?: number[]
  differentFirst?: boolean
  differentOddEven?: boolean
  firstHeader?: string
  firstFooter?: string
  evenHeader?: string
  evenFooter?: string
  /** Header/footer "Align with page margins" (Excel default true; stored only when false). */
  hfAlignWithMargins?: boolean
  /** Header/footer "Scale with document" (Excel default true; stored only when false). */
  hfScaleWithDoc?: boolean
}

export interface RowColGroup {
  start: number
  end: number
  level: number
  collapsed?: boolean
}

/** View > Workbook Views, besides Normal. */
export type SheetViewMode = 'pageBreakPreview' | 'pageLayout'

/** All per-sheet settings that are NOT cell contents. Every field is undoable via setSheetProp. */
export interface SheetProps {
  name: string
  tabColor?: string
  hidden?: boolean
  showGridlines: boolean
  showHeaders: boolean
  /** Of the view shown now. */
  zoom: number
  /** Absent: Normal view. */
  view?: SheetViewMode
  /** Zoom of the views not shown now. */
  viewZooms?: Partial<Record<SheetViewMode | 'normal', number>>
  rightToLeft?: boolean
  freeze?: FreezePanes
  split?: SplitPanes
  defaultRowHeight: number
  defaultColWidth: number
  /** Every row from this one to the end of the sheet is hidden (files: zeroHeight). */
  hiddenFrom?: number
  /** The outline symbols beside the headers are switched off (Ctrl+8). */
  hideOutline?: boolean
  merges: RangeAddress[]
  conditionalFormats: ConditionalFormat[]
  dataValidations: DataValidation[]
  autoFilter?: AutoFilter
  tables: TableDef[]
  charts: ChartDef[]
  /** A chart sheet: the tab shows its (only) chart and has no cells. */
  chartSheet?: boolean
  images: ImageDef[]
  /** Shapes, text boxes, lines, groups and form controls (core/shapes/types.ts). Absent = none. */
  shapes?: ShapeDef[]
  /** In-cell sparklines (Insert › Sparklines). Absent = none. */
  sparklines?: SparklineGroup[]
  protection?: SheetProtection
  /** Cells that can be edited while the sheet is protected. Absent = none. */
  protectedRanges?: ProtectedRange[]
  print?: PrintSettings
  /** Outline groups, nested: a line at level 2 is inside a level-1 and a level-2 group (see commands/outline.ts). */
  rowGroups: RowColGroup[]
  colGroups: RowColGroup[]
  /** Outline summary rows sit above their detail rows (Excel's default is below). */
  summaryAbove?: boolean
  /** Outline summary columns sit left of their detail columns (Excel's default is right). */
  summaryLeft?: boolean
  /** PivotTables whose report lives on this sheet (Insert › PivotTable). Absent = none. */
  pivots?: PivotDef[]
  /** The last sort of a range without a filter. */
  sortState?: SortState
  /** Error indicators the user dismissed. Absent = none. */
  ignoredErrors?: IgnoredError[]
  /** Cells shown in the Watch Window. Absent = none. */
  watches?: CellAddress[]
  /** What-If scenarios. Absent = none. */
  scenarios?: Scenario[]
  /** An advanced filter applied in place (it takes the place of `autoFilter`); its rows are hidden. */
  advancedFilter?: { range: RangeAddress; criteria?: RangeAddress; unique?: boolean }
}

/** Values to put into some cells of the sheet (Data > What-If Analysis > Scenario Manager). */
export interface Scenario {
  name: string
  cells: { row: number; col: number; value: CellValue }[]
  comment?: string
  user?: string
  /** On a protected sheet it cannot be changed; stored only when false. */
  locked?: boolean
  /** On a protected sheet it is not listed. */
  hidden?: boolean
}

export interface DefinedName {
  name: string
  /** Formula text without "=", e.g. "Sheet1!$A$1:$A$10" or "0.07" */
  formula: string
  /** Sheet id when scoped to a sheet; undefined = workbook scope. */
  scopeSheetId?: string
  comment?: string
  /** Not listed anywhere (files hold settings such as Solver's in such names). */
  hidden?: boolean
}

export interface WorkbookProps {
  title?: string
  author?: string
  /** `autoNoTable`: automatic except for data tables (they wait for F9). */
  calcMode: 'automatic' | 'autoNoTable' | 'manual'
  iterativeCalc?: { enabled: boolean; maxIterations: number; maxChange: number }
  /** Default font for the workbook. With `scheme`, `name` is that font of the theme and changes with it. */
  defaultFont: { name: string; size: number; scheme?: 'minor' | 'major'; color?: string }
  /** Absent: the default Office theme. */
  theme?: WorkbookTheme
  /** Named cell styles this workbook has; the built-in ones need no entry until they are used or changed. */
  cellStyles?: NamedStyle[]
  /** Absent: the sheets can be rearranged freely. */
  protection?: WorkbookProtection
  fileSharing?: FileSharing
  /** Marked as final: editing starts with "Edit Anyway" (the _MarkAsFinal property of the file). */
  final?: boolean
  /** When the workbook opens, links to other workbooks are not updated, or without asking. Absent: ask. */
  updateLinks?: 'never' | 'always'
  /** Get Data: where tables come from and how they are cleaned up (core/query). */
  queries?: QueryDef[]
  /** Saved actions kept in this workbook (core/actions). They never run by themselves. */
  actions?: SavedAction[]
  /** What slicers and timelines filter (core/slicers). */
  slicers?: SlicerCache[]
  /** Custom slicer and timeline styles of the opened file. */
  slicerStyles?: SlicerStyle[]
  /** Custom table and PivotTable styles of the opened file. */
  tableStyles?: CustomTableStyle[]
  /** Styles of the file for new tables and PivotTables, where they are not Excel's own defaults. */
  defaultStyles?: { table?: string; pivot?: string }
  /** View > Custom Views (commands/customViews.ts), in the order they were made. */
  customViews?: CustomView[]
  /** The windows the file was saved with, the first one first (io/viewXml.ts). Absent: one, at the top of the first sheet. */
  windows?: BookWindow[]
}

/** How the workbook is open in one window. */
export interface BookWindow {
  /** The sheet it shows. */
  sheet?: string
  /** Place on the screen (px); known when there are several. */
  bounds?: { x: number; y: number; width: number; height: number }
  hidden?: boolean
  /** By sheet id; sheets that are shown from their beginning, with A1 selected, are not listed for the first window. */
  sheets: Record<string, SheetPlace>
}
/** Where a sheet stands in one window. Absent parts: the beginning. */
export interface SheetPlace {
  /** View, zooms, gridlines, headings, panes. The first window has none: its settings are those of the sheet. */
  view?: Partial<Pick<SheetProps, 'view' | 'zoom' | 'viewZooms' | 'showGridlines' | 'showHeaders' | 'hideOutline' | 'freeze' | 'split'>>
  /** First cell of the upper left pane, or of the unsplit sheet. Not with frozen panes. */
  top?: CellAddress
  /** First cell of the lower right pane, or of what scrolls beside frozen panes. */
  corner?: CellAddress
  /** The pane of a split that has the keys. Absent: the lower right one. */
  pane?: 'tl' | 'tr' | 'bl' | 'br'
  active?: CellAddress
  /** Absent: the active cell alone. */
  ranges?: RangeAddress[]
}

/** How a custom view shows one sheet. Absent parts are as on a new sheet. */
export interface CustomSheetView {
  zoom: number
  view?: SheetViewMode
  showGridlines?: boolean
  showHeaders?: boolean
  showFormulas?: boolean
  /** The sheet itself is hidden. */
  hidden?: boolean
  freeze?: FreezePanes
  /** Split panes: how many rows and columns the upper left one shows, and the first cell of the lower right one. */
  split?: { rows: number; cols: number; to?: CellAddress }
  topLeft?: CellAddress
  active?: CellAddress
  print?: PrintSettings
  /** Hidden by hand (0-based, inclusive); what the filter hides is not listed. */
  hiddenRows?: [number, number][]
  hiddenCols?: [number, number][]
  filter?: AutoFilter
}
export interface CustomView {
  /** GUID, upper case, without braces. */
  id: string
  name: string
  /** Includes the print settings. */
  print: boolean
  /** Includes hidden rows, columns and filters. */
  hidden: boolean
  /** The sheet that was active. */
  sheetId?: string
  /** By sheet id. */
  sheets: Record<string, CustomSheetView>
}

/** Kinds of formatting a cell style can include, as in Excel's Style dialog. */
export type StylePart = 'number' | 'alignment' | 'font' | 'border' | 'fill' | 'protection'
export interface NamedStyle {
  name: string
  style: CellStyle
  /** What applying the style changes; anything else on the cell stays. */
  parts: StylePart[]
  /** Excel's number for a built-in style (0 = Normal), with the outline level of RowLevel / ColLevel. */
  builtinId?: number
  iLevel?: number
  /** A built-in style the user changed. */
  custom?: boolean
  hidden?: boolean
}

// ---------------------------------------------------------------------------
// Structural changes (used for formula reference adjustment)
// ---------------------------------------------------------------------------

export type StructuralChange =
  /**
   * Band edits. `ids` (set once the edit has been applied) are the permanent row / column ids of the
   * inserted lines (insert*) or of the removed lines (delete*), in logical order — see Sheet.rows.
   */
  /** `dropped`: ids pushed off the end of the sheet by this insert, in logical order (empty if none). */
  | { kind: 'insertRows'; sheetId: string; at: number; count: number; ids?: Int32Array; dropped?: Int32Array }
  | { kind: 'deleteRows'; sheetId: string; at: number; count: number; ids?: Int32Array }
  | { kind: 'insertCols'; sheetId: string; at: number; count: number; ids?: Int32Array; dropped?: Int32Array }
  | { kind: 'deleteCols'; sheetId: string; at: number; count: number; ids?: Int32Array }
  /** Cells in `from` moved by (dRow, dCol) — cut/paste or drag-move. */
  | { kind: 'moveRange'; sheetId: string; from: RangeAddress; toSheetId: string; dRow: number; dCol: number }
  /**
   * Insert / delete cells: on lines `from`..`to` of the other axis only, everything at or after `at`
   * moves by `count` (axis 'row' = down / up). Used for table rows and columns.
   */
  | { kind: 'shiftCells'; sheetId: string; axis: 'row' | 'col'; at: number; count: number; insert: boolean; from: number; to: number }
  | { kind: 'renameSheet'; sheetId: string; oldName: string; newName: string }
  | { kind: 'deleteSheet'; sheetId: string; name: string }
