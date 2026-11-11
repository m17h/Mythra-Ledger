/**
 * Argument help for the Function Arguments dialog and the inline formula tooltip.
 *
 * `functionArgs(name)` parses a function's signature into arguments ("number1", "[number2]",
 * "...") and attaches a description: a per-function text when one is known, otherwise a
 * description chosen by the argument's name (most of Excel's argument names are shared).
 */
import { getFunction } from './functions/registry'

export interface ArgInfo {
  /** As shown in the signature, without brackets ("number1", "value_if_true"). */
  name: string
  optional: boolean
  /** The argument repeats (the signature continues with "..."). */
  repeating: boolean
  description: string
}

/** Descriptions keyed by argument name (digits stripped: number1 -> number). */
const BY_NAME: Record<string, string> = {
  number: 'is a number, or a reference or formula that evaluates to a number. Up to 255 numbers can be given.',
  value: 'is a value: a number, text, logical value, reference or array. Up to 255 values can be given.',
  text: 'is the text, or a reference to a cell that contains text.',
  logical: 'is a condition that evaluates to TRUE or FALSE. Up to 255 conditions can be tested.',
  logical_test: 'is any value or expression that can be evaluated to TRUE or FALSE.',
  value_if_true: 'is the value that is returned if Logical_test is TRUE. If omitted, TRUE is returned.',
  value_if_false: 'is the value that is returned if Logical_test is FALSE. If omitted, FALSE is returned.',
  value_if_error: 'is any value or expression returned if Value is an error.',
  value_if_na: 'is any value or expression returned if Value is #N/A.',
  lookup_value: 'is the value to search for. It can be a value, a reference or a text string.',
  table_array: 'is a table of text, numbers or logical values in which data is retrieved. The first column (or row) is searched.',
  col_index_num: 'is the column number in Table_array from which the matching value should be returned. The first column of values is 1.',
  row_index_num: 'is the row number in Table_array from which the matching value should be returned. The first row of values is 1.',
  range_lookup: 'is a logical value: TRUE or omitted finds the closest match (sorted data); FALSE finds an exact match.',
  lookup_array: 'is the range or array to search.',
  lookup_vector: 'is a range containing only one row or one column of text, numbers or logical values, sorted ascending.',
  result_vector: 'is a range containing only one row or column, the same size as Lookup_vector.',
  return_array: 'is the range or array to return values from.',
  if_not_found: 'is returned if no match is found.',
  match_mode: 'specifies how to match: 0 exact (default), -1 exact or next smaller, 1 exact or next larger, 2 wildcard match.',
  search_mode: 'specifies the search order: 1 first-to-last (default), -1 last-to-first, 2 binary ascending, -2 binary descending.',
  match_type: 'is 1 (largest value <= lookup_value, sorted ascending), 0 (exact match) or -1 (smallest value >= lookup_value, sorted descending).',
  range: 'is the range of cells you want evaluated.',
  criteria: 'is the condition in the form of a number, expression or text that defines which cells will be counted or added.',
  criteria_range: 'is the range of cells you want evaluated for the particular condition.',
  sum_range: 'are the actual cells to sum. If omitted, the cells in range are used.',
  average_range: 'are the actual cells to be used to find the average. If omitted, the cells in range are used.',
  max_range: 'are the cells in which to determine the maximum.',
  min_range: 'are the cells in which to determine the minimum.',
  array: 'is an array or range of values.',
  ref: 'is a reference to a cell or range of cells.',
  reference: 'is a reference to a cell or range of cells.',
  rows: 'is the number of rows.',
  cols: 'is the number of columns.',
  columns: 'is the number of columns.',
  row_num: 'is the row number in the reference or array.',
  column_num: 'is the column number in the reference or array.',
  area_num: 'selects a range in Reference from which to return the intersection; the first area is 1.',
  num_digits: 'is the number of digits to which you want to round. Negative rounds to the left of the decimal point; zero to the nearest integer.',
  num_chars: 'is the number of characters to extract. If omitted, 1 is assumed.',
  start_num: 'is the position of the first character to extract (the first character is 1).',
  old_text: 'is the text in which you want to replace some characters.',
  new_text: 'is the text that will replace characters in Old_text.',
  instance_num: 'specifies which occurrence of Old_text you want to replace. If omitted, every instance is replaced.',
  find_text: 'is the text you want to find.',
  within_text: 'is the text containing the text you want to find.',
  delimiter: 'is the character or string to insert between each text item.',
  ignore_empty: 'if TRUE (default), ignores empty cells.',
  date: 'is a date serial number or date text.',
  serial_number: 'is a date-time code (serial number) used by the spreadsheet for date and time calculation.',
  start_date: 'is a serial date number that represents the start date.',
  end_date: 'is a serial date number that represents the end date.',
  days: 'is the number of non-weekend and non-holiday days before or after Start_date.',
  months: 'is the number of months before or after Start_date.',
  holidays: 'is an optional set of one or more serial date numbers to exclude from the working calendar, such as holidays.',
  weekend: 'is a number or string specifying when weekends occur.',
  return_type: 'is a number that determines the type of return value.',
  year: 'is a number from 1900 to 9999.',
  month: 'is a number from 1 to 12 representing the month of the year.',
  day: 'is a number from 1 to 31 representing the day of the month.',
  hour: 'is a number from 0 to 23 representing the hour.',
  minute: 'is a number from 0 to 59 representing the minute.',
  second: 'is a number from 0 to 59 representing the second.',
  rate: 'is the interest rate per period. For example, use 6%/4 for quarterly payments at 6% APR.',
  nper: 'is the total number of payment periods.',
  pmt: 'is the payment made each period; it cannot change over the life of the investment.',
  pv: 'is the present value: the total amount that a series of future payments is worth now.',
  fv: 'is the future value, or a cash balance you want to attain after the last payment is made. If omitted, zero is used.',
  type: 'is a logical value: payment at the beginning of the period = 1; payment at the end of the period = 0 or omitted.',
  per: 'is the period for which you want to find the interest and must be in the range 1 to Nper.',
  guess: 'is your guess for what the result will be. If omitted, 0.1 (10 percent) is used.',
  values: 'is an array or a reference to cells that contain numbers.',
  dates: 'is a schedule of payment dates that corresponds to the cash-flow payments.',
  settlement: 'is the security’s settlement date, expressed as a serial date number.',
  maturity: 'is the security’s maturity date, expressed as a serial date number.',
  basis: 'is the type of day count basis to use (0 US 30/360, 1 actual/actual, 2 actual/360, 3 actual/365, 4 European 30/360).',
  frequency: 'is the number of coupon payments per year (1, 2 or 4).',
  x: 'is the value for which you want to evaluate the function.',
  "known_y's": 'is the dependent array or range of numeric data.',
  "known_x's": 'is the independent array or range of numeric data.',
  k: 'is the position (from the largest or smallest) in the array or range of the value to return.',
  significance: 'is the multiple to which you want to round.',
  mode: 'controls the direction or method of the calculation.',
  probability: 'is a probability associated with the distribution, a number between 0 and 1 inclusive.',
  mean: 'is the arithmetic mean of the distribution.',
  standard_dev: 'is the standard deviation of the distribution, a positive number.',
  cumulative: 'is a logical value: TRUE for the cumulative distribution function; FALSE for the probability density function.',
  alpha: 'is the significance level used to compute the confidence level, a number greater than 0 and less than 1.',
  trials: 'is the number of independent trials.',
  number_s: 'is the number of successes in trials.',
  probability_s: 'is the probability of success on each trial.',
  deg_freedom: 'is a positive integer indicating the number of degrees of freedom.',
  significance_level: 'is the significance level.',
  base: 'is the base of the logarithm or number system.',
  power: 'is the exponent to which the base number is raised.',
  divisor: 'is the number by which to divide.',
  numerator: 'is the dividend.',
  denominator: 'is the divisor.',
  multiple: 'is the multiple to which you want to round.',
  format_text: 'is a number format in text form, such as "0.00" or "m/d/yyyy".',
  decimals: 'is the number of digits to the right of the decimal point. If omitted, 2 is assumed.',
  no_commas: 'is a logical value: TRUE to omit commas from the returned text.',
  pattern: 'is the regular expression that describes the pattern of text.',
  replacement: 'is the text that replaces instances of the pattern.',
  case_sensitivity: 'determines whether the match is case-sensitive: 0 case-sensitive (default), 1 case-insensitive.',
  include: 'is a Boolean array whose height or width is the same as the array, TRUE for each row/column to keep.',
  if_empty: 'is returned if every value in the included array is empty (filter returns nothing).',
  sort_index: 'is a number indicating the row or column to sort by.',
  sort_order: 'is a number indicating the sort order: 1 ascending (default), -1 descending.',
  by_col: 'is a logical value: FALSE to sort/compare by row (default), TRUE by column.',
  exactly_once: 'is a logical value: TRUE returns only values that occur exactly once.',
  function: 'is a LAMBDA, or a function name such as SUM, that is applied to the values.',
  lambda: 'is a LAMBDA that is applied to each value.',
  name: 'is the name to assign; it must start with a letter.',
  name_value: 'is the value or calculation assigned to the name.',
  calculation_or_name: 'is the next name, or the calculation that uses all the names; it must be last.',
  parameter_or_calculation: 'is a parameter name, or (last) the calculation that uses the parameters.',
  initial_value: 'is the starting value for the accumulator.',
  wrap_count: 'is the maximum number of values in each row or column.',
  pad_with: 'is the value with which to pad. Default is #N/A.',
  ignore: 'chooses which values to ignore: 0 keep all (default), 1 blanks, 2 errors, 3 blanks and errors.',
  scan_by_column: 'scans the array by column when TRUE; by row (default) when FALSE.',
  row_fields: 'is a column-oriented array or range containing the values used to group rows and generate row headers.',
  col_fields: 'is a column-oriented array or range containing the values used to group columns and generate column headers.',
  field_headers: 'specifies whether the fields have headers and whether they are shown: 0 no, 1 yes but hide, 2 no but generate, 3 yes and show. Omitted: automatic.',
  total_depth: 'determines totals: 0 none, 1 grand totals, 2 grand and subtotals; negative puts totals at the top. Omitted: automatic.',
  row_total_depth: 'determines row totals: 0 none, 1 grand totals, 2 grand and subtotals; negative puts totals at the top.',
  col_total_depth: 'determines column totals: 0 none, 1 grand totals, 2 grand and subtotals; negative puts totals first.',
  row_sort_order: 'is a number (or array) referring to columns of row_fields then values to sort rows by; negative sorts descending.',
  col_sort_order: 'is a number (or array) referring to columns of col_fields then values to sort columns by; negative sorts descending.',
  filter_array: 'is a column-oriented Boolean array; rows where it is TRUE are included.',
  field_relationship: 'for several row fields: 0 hierarchy (default), 1 table (each column sorted independently, no subtotals).',
  relative_to: 'selects the comparison set passed to two-argument functions such as PERCENTOF: 0 column totals (default), 1 row totals, 2 grand total, 3 parent column total, 4 parent row total.',
  trim_rows: 'determines which rows to trim: 0 none, 1 leading blank rows, 2 trailing blank rows, 3 both (default).',
  trim_cols: 'determines which columns to trim: 0 none, 1 leading blank columns, 2 trailing blank columns, 3 both (default).',
  target_date: 'is the date for which you want to predict a value. It must be after the end of the historical timeline.',
  timeline: 'is an array or range of dates or numbers with a constant step, matching Values. Gaps are allowed (up to 30%).',
  seasonality: 'is the length of the seasonal pattern: 1 or omitted detects it automatically, 0 means no seasonality.',
  data_completion: 'treats missing points as the average of their neighbours when 1 (default) or as zeros when 0.',
  aggregation: 'combines values with the same time stamp: 1 AVERAGE (default), 2 COUNT, 3 COUNTA, 4 MAX, 5 MEDIAN, 6 MIN, 7 SUM.',
  confidence_level: 'is a number between 0 and 1 (exclusive) for the confidence interval. Default is 0.95.',
  statistic_type: 'is a number from 1 to 8: 1 alpha, 2 beta, 3 gamma, 4 MASE, 5 SMAPE, 6 MAE, 7 RMSE, 8 step size.',
  xml: 'is a string in valid XML format.',
  xpath: 'is a string in standard XPath format selecting the data to return.',
  url: 'is the URL of the web service.',
  source: 'is the source: a currency code, URL or file path depending on the function.',
  target: 'is the target currency code.',
  full_precision: 'is a logical value: TRUE shows all significant digits; FALSE (default) uses currency-specific rounding.',
  triangulation_precision: 'is an integer of 3 or greater: the significant digits used for the intermediate euro value.',
  data_field: 'is the name of the PivotTable value field (e.g. "Sum of Sales") enclosed in quotation marks.',
  pivot_table: 'is a reference to any cell in the PivotTable that contains the data you want to retrieve.',
  field: 'is the name of a PivotTable field.',
  item: 'is the name of a PivotTable item in the preceding field.',
  connection: 'is the name of the connection to the cube.',
  member_expression: 'is a multidimensional expression (MDX) that evaluates to a member or tuple.',
  stock: 'is the ticker symbol or financial instrument.',
  prompt_part: 'is text describing the task or question.',
  context: 'is a reference or value providing context for the prompt.',
  python_code: 'is the Python code to run.',
  data_subset: 'are the values in the subset.',
  data_all: 'are all the values, of which the subset is a part.'
}

/** Per-function argument descriptions where the shared name would be misleading. */
const BY_FUNCTION: Record<string, Record<string, string>> = {
  IF: { logical_test: 'is any value or expression that can be evaluated to TRUE or FALSE.' },
  SUMIF: { range: 'is the range of cells you want evaluated by the criteria.', criteria: 'is the condition that defines which cells will be added, e.g. 32, ">32", "apples".' },
  COUNTIF: { range: 'is the range of cells from which you want to count non-blank cells.', criteria: 'is the condition that defines which cells will be counted, e.g. 32, ">32", "apples".' },
  ROUND: { number: 'is the number you want to round.' },
  ROUNDUP: { number: 'is any real number that you want rounded up.' },
  ROUNDDOWN: { number: 'is any real number that you want rounded down.' },
  LEFT: { text: 'is the text string containing the characters you want to extract.', num_chars: 'specifies how many characters you want LEFT to extract; 1 if omitted.' },
  RIGHT: { text: 'is the text string containing the characters you want to extract.', num_chars: 'specifies how many characters you want to extract; 1 if omitted.' },
  MID: { text: 'is the text string from which you want to extract the characters.', num_chars: 'specifies how many characters to return from Text.' },
  INDEX: { array: 'is a range of cells or an array constant.' },
  OFFSET: { reference: 'is the reference from which you want to base the offset.', rows: 'is the number of rows, up or down, that you want the result to refer to.', cols: 'is the number of columns, left or right, that you want the result to refer to.', height: 'is the height, in number of rows, of the result (default: same as Reference).', width: 'is the width, in number of columns, of the result (default: same as Reference).' },
  SEQUENCE: { rows: 'is the number of rows to return.', columns: 'is the number of columns to return.', start: 'is the first number in the sequence.', step: 'is the amount to increment each subsequent value.' },
  PMT: { pv: 'is the present value: the total amount that a series of future payments is worth now (the loan amount).' },
  TEXT: { value: 'is a number, a formula that evaluates to a numeric value, or a reference to a cell containing a numeric value.' },
  EUROCONVERT: { number: 'is the currency value you want to convert, or a reference to a cell containing it.', source: 'is a three-letter ISO code of the source currency, e.g. "DEM" or "EUR".', target: 'is a three-letter ISO code of the target currency.' },
  BAHTTEXT: { number: 'is a number you want to convert to Thai text.' },
  GROUPBY: { values: 'is a column-oriented array or range of the data to aggregate.' },
  PIVOTBY: { values: 'is a column-oriented array or range of the data to aggregate.' },
  TRIMRANGE: { range: 'is the range (or array) to trim.' },
  'FORECAST.ETS': { values: 'are the historical values for which you want to forecast the next points.' },
  'FORECAST.ETS.CONFINT': { values: 'are the historical values for which you want to forecast the next points.' },
  'FORECAST.ETS.SEASONALITY': { values: 'are the historical values.' },
  'FORECAST.ETS.STAT': { values: 'are the historical values.' }
}

function lookupDescription(fn: string, arg: string): string {
  const key = arg.toLowerCase()
  const base = key.replace(/\d+$/, '')
  const f = BY_FUNCTION[fn.toUpperCase()]
  const text = f?.[key] ?? f?.[base] ?? BY_NAME[key] ?? BY_NAME[base]
  if (text) return text
  if (/^value\d*$|^val/.test(key)) return BY_NAME.value
  if (/num|number/.test(key)) return 'is the number to use.'
  if (/text|string/.test(key)) return 'is the text to use.'
  if (/array|range/.test(key)) return 'is an array or range.'
  return 'is an argument of ' + fn.toUpperCase() + '.'
}

/** Parse "SUM(number1, [number2], ...)" into arguments with descriptions. */
export function functionArgs(name: string): ArgInfo[] {
  const def = getFunction(name.toUpperCase())
  if (!def) return []
  const sig = def.signature
  const open = sig.indexOf('(')
  const close = sig.lastIndexOf(')')
  const inner = sig.slice(open + 1, close)
  const parts = inner.split(',').map((p) => p.trim()).filter(Boolean)
  const out: ArgInfo[] = []
  let depth = 0
  for (const p of parts) {
    if (p === '...' || p === '…') {
      // The repeating group is the trailing arguments numbered like the last one
      // (number2; logical_test1 + value_if_true1; criteria_range2 + criteria2).
      const last = out[out.length - 1]
      if (!last) continue
      const num = /\d+$/.exec(last.name)?.[0]
      for (let i = out.length - 1; i >= 0; i--) {
        if (num === undefined ? i !== out.length - 1 : !out[i].name.endsWith(num)) break
        out[i].repeating = true
      }
      continue
    }
    const opens = p.startsWith('[') || depth > 0
    depth += (p.match(/\[/g)?.length ?? 0) - (p.match(/\]/g)?.length ?? 0)
    const nm = p.replace(/[[\]]/g, '').trim()
    out.push({ name: nm, optional: opens, repeating: false, description: lookupDescription(def.name, nm) })
  }
  return out
}

/** The ArgInfo that applies at argument position `index` (repeating arguments cover the rest). */
export function argAt(args: ArgInfo[], index: number): { arg: ArgInfo; displayName: string } | null {
  if (!args.length) return null
  if (index < args.length) return { arg: args[index], displayName: args[index].name }
  const first = args.findIndex((a) => a.repeating)
  if (first < 0) return null
  // Repeat the trailing group, renumbering (number2 -> number3, criteria_range2 -> criteria_range3).
  const group = args.slice(first)
  const extra = index - first
  const a = group[extra % group.length]
  const m = /\d+$/.exec(a.name)
  if (!m) return { arg: a, displayName: a.name }
  return { arg: a, displayName: a.name.slice(0, m.index) + (Number(m[0]) + Math.floor(extra / group.length)) }
}
