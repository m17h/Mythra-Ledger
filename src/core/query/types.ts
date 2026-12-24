/**
 * Get Data: a query is a source and an ordered list of clean-up steps. The definition is plain data
 * (WorkbookProps.queries), so it takes part in undo, AutoRecover and the document host like any other
 * setting; its result is an ordinary table on a sheet. Nothing here reads a file or an address:
 * ./run.ts gets the bytes from whoever calls it.
 */
import type { CellValue } from '../model/types'

/** Dates and times are the sheet's serial numbers; the column type says that they are. */
export type QueryType = 'any' | 'text' | 'number' | 'integer' | 'currency' | 'percent' | 'date' | 'time' | 'datetime' | 'logical'

export interface CsvOptions {
  /** Absent: found out from the text. Several characters are allowed. */
  delimiter?: string
  /** A label of the Encoding standard. Absent: UTF-8 or UTF-16 by its mark, else Windows-1252. */
  encoding?: string
  /** Quotation marks are ordinary characters. */
  noQuotes?: boolean
}
export type SheetItem = { kind: 'sheet' | 'table' | 'name'; name: string }
/** What is taken out of one file. */
export type FileContent =
  | { as: 'csv'; csv?: CsvOptions }
  /** `range`: only these cells of a sheet. */
  | { as: 'excel'; item?: SheetItem; range?: string }
  /** `path`: names (or positions) to follow to the list of rows. `columns`: which parts of a row, as paths; absent: all there are. */
  | { as: 'json'; path?: (string | number)[]; columns?: string[][] }
  /** `table`: which table of the page, from 0. */
  | { as: 'html'; table?: number }

export type QuerySource =
  | { kind: 'file'; path: string; content: FileContent }
  | { kind: 'web'; url: string; content: FileContent }
  /** Every file of a folder whose name fits (`*` and `?`), one below the other. */
  | { kind: 'folder'; path: string; pattern?: string; content: FileContent; /** Files of folders below it as well. */ deep?: boolean; /** The first row of every file holds the headers. */ headers?: boolean }
  | { kind: 'sqlite'; path: string; table: string }
  /** A table, name or range ("Sheet1!A1:C9") of this workbook. */
  | { kind: 'workbook'; ref: string }
  /** The result of another query. */
  | { kind: 'query'; id: string }

export type Test = 'equals' | 'notEquals' | 'greater' | 'greaterOrEqual' | 'less' | 'lessOrEqual' | 'contains' | 'notContains' | 'begins' | 'notBegins' | 'ends' | 'notEnds' | 'blank' | 'notBlank'
export interface Condition { column: string; test: Test; value?: CellValue }
export type Aggregate = 'sum' | 'average' | 'median' | 'min' | 'max' | 'count' | 'countValues' | 'distinct' | 'first' | 'last' | 'join'
export type JoinKind = 'left' | 'right' | 'full' | 'inner' | 'leftAnti' | 'rightAnti'
export type TextChange = 'trim' | 'clean' | 'upper' | 'lower' | 'proper' | 'length' | 'prefix' | 'suffix'
export type NumberChange = 'add' | 'subtract' | 'multiply' | 'divide' | 'round' | 'roundUp' | 'roundDown' | 'abs' | 'remainder'
export type DateChange = 'date' | 'time' | 'year' | 'quarter' | 'month' | 'monthName' | 'week' | 'day' | 'weekday' | 'weekdayName' | 'hour' | 'minute' | 'startOfMonth' | 'endOfMonth' | 'startOfYear'
export type Extract = 'first' | 'last' | 'range' | 'before' | 'after' | 'between'

export type StepBody =
  /** The first row becomes the headers. */
  | { op: 'headers' }
  /** The headers become the first row. */
  | { op: 'demote' }
  | { op: 'rows'; how: 'skip' | 'skipLast' | 'keep' | 'keepLast' | 'keepRange'; count: number; from?: number }
  | { op: 'removeBlank' }
  /** Without columns: whole rows. */
  | { op: 'distinct'; columns?: string[]; keepDuplicates?: boolean }
  | { op: 'errors'; how: 'remove' | 'keep'; columns?: string[] }
  | { op: 'replaceErrors'; columns: string[]; value: CellValue }
  | { op: 'select'; columns: string[] }
  | { op: 'remove'; columns: string[] }
  | { op: 'reorder'; columns: string[] }
  | { op: 'rename'; names: [from: string, to: string][] }
  | { op: 'duplicate'; column: string; name: string }
  /** `locale`: how numbers and dates are written in the text ("de-DE"). */
  | { op: 'types'; types: [column: string, type: QueryType][]; locale?: string }
  | { op: 'filter'; conditions: Condition[]; or?: boolean }
  /** Rows whose value is (or with `not`, is not) one of these. */
  | { op: 'pick'; column: string; values: CellValue[]; not?: boolean }
  | { op: 'sort'; keys: { column: string; desc?: boolean }[] }
  | { op: 'reverse' }
  | { op: 'replace'; columns: string[]; find: CellValue; with: CellValue; /** The whole value has to be the same. */ whole?: boolean }
  | { op: 'text'; columns: string[]; how: TextChange; text?: string }
  | { op: 'number'; columns: string[]; how: NumberChange; by?: number }
  | { op: 'date'; columns: string[]; how: DateChange; locale?: string }
  | { op: 'extract'; columns: string[]; how: Extract; count?: number; start?: number; /** The delimiter (the first one for `between`). */ before?: string; /** The second delimiter of `between`. */ after?: string }
  | { op: 'split'; column: string; by: 'delimiter' | 'positions' | 'length'; delimiter?: string; at?: 'each' | 'first' | 'last'; positions?: number[]; length?: number; /** New rows instead of columns. */ rows?: boolean; /** Names of the new columns (their number stays the same at every refresh). */ into?: string[] }
  | { op: 'merge'; columns: string[]; separator: string; name: string }
  | { op: 'fill'; columns: string[]; up?: boolean }
  | { op: 'index'; name: string; from: number; step: number }
  /** A formula of this app with columns in square brackets: [Price]*[Quantity]. */
  | { op: 'custom'; name: string; formula: string; type?: QueryType; /** Rows where a used column is blank give a blank, as in Excel's own query formulas. */ blank?: boolean }
  | { op: 'conditional'; name: string; rules: (Condition & { then: CellValue; /** `then` is the value of this column. */ thenColumn?: string })[]; otherwise: CellValue; otherwiseColumn?: string }
  | { op: 'group'; by: string[]; values: { name: string; how: Aggregate; column?: string }[] }
  /** The values of `column` become columns, filled from `values`. */
  | { op: 'pivot'; column: string; values: string; how: Aggregate }
  /** `others`: every column but these. */
  | { op: 'unpivot'; columns: string[]; others?: boolean; attribute: string; value: string }
  | { op: 'transpose' }
  | { op: 'append'; queries: string[] }
  | { op: 'join'; query: string; left: string[]; right: string[]; kind: JoinKind; /** Columns taken from the other query. Absent: all. */ take?: string[]; /** What they are called here. */ names?: string[]; prefix?: string }

/** `label`: what the step is called, when it has a name of its own (from a file made with Excel, or given by the user). */
export type Step = StepBody & { label?: string }

export interface QueryLoad {
  /** The table the result is in. Absent: connection only. */
  tableId?: string
  /** Names of the table's columns that come from the query; anything else in it is the user's. */
  columns?: string[]
}
export interface QueryDef {
  id: string
  name: string
  description?: string
  source: QuerySource
  steps: Step[]
  load: QueryLoad
  /** Refresh when the workbook opens (once the user has allowed its sources). */
  refreshOnOpen?: boolean
  /** Refresh every so many minutes. */
  every?: number
  last?: { at: number; rows: number; errors: number }
  /** Made in Excel, as the file has it: read-only here, unless its steps are known (`source` and `steps`). */
  excel?: { m: string; /** Why it cannot be refreshed here. */ why?: string }
}

export interface QueryColumn { name: string; type: QueryType }
export interface QueryTable { columns: QueryColumn[]; rows: CellValue[][] }

/** A problem of the definition or its data, in words for the user. `step`: -1 is the source. */
export class QueryError extends Error {
  constructor(message: string, public step?: number, public query?: string) { super(message) }
}
export const MAX_QUERY_COLUMNS = 16_384
