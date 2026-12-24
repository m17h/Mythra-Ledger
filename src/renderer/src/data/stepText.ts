/** Words for the parts of a query, and which steps have settings. */
import type { Aggregate, Condition, DateChange, Extract, JoinKind, NumberChange, QueryColumn, QueryTable, QueryType, Step, Test, TextChange } from '@core/query'

export const TYPE_NAMES: [QueryType, string][] = [['any', 'Any'], ['text', 'Text'], ['number', 'Decimal Number'], ['integer', 'Whole Number'], ['currency', 'Currency'], ['percent', 'Percentage'], ['date', 'Date'], ['time', 'Time'], ['datetime', 'Date/Time'], ['logical', 'True/False']]
export const TYPE_SIGNS: Record<QueryType, string> = { any: 'ABC\n123', text: 'ABC', number: '1.2', integer: '123', currency: '$', percent: '%', date: 'Date', time: 'Time', datetime: 'D/T', logical: 'T/F' }
export const TEST_NAMES: [Test, string][] = [['equals', 'equals'], ['notEquals', 'does not equal'], ['greater', 'is greater than'], ['greaterOrEqual', 'is greater than or equal to'], ['less', 'is less than'], ['lessOrEqual', 'is less than or equal to'], ['begins', 'begins with'], ['notBegins', 'does not begin with'], ['ends', 'ends with'], ['notEnds', 'does not end with'], ['contains', 'contains'], ['notContains', 'does not contain'], ['blank', 'is blank'], ['notBlank', 'is not blank']]
export const TOTAL_NAMES: [Aggregate, string][] = [['sum', 'Sum'], ['average', 'Average'], ['median', 'Median'], ['min', 'Min'], ['max', 'Max'], ['count', 'Count Rows'], ['countValues', 'Count Values'], ['distinct', 'Count Distinct Values'], ['first', 'First'], ['last', 'Last'], ['join', 'Join as Text']]
export const JOIN_NAMES: [JoinKind, string][] = [['left', 'Left Outer (all from first, matching from second)'], ['right', 'Right Outer (all from second, matching from first)'], ['full', 'Full Outer (all rows from both)'], ['inner', 'Inner (only matching rows)'], ['leftAnti', 'Left Anti (rows only in first)'], ['rightAnti', 'Right Anti (rows only in second)']]
export const TEXT_NAMES: [TextChange, string][] = [['lower', 'lowercase'], ['upper', 'UPPERCASE'], ['proper', 'Capitalize Each Word'], ['trim', 'Trim'], ['clean', 'Clean'], ['length', 'Length'], ['prefix', 'Add Prefix'], ['suffix', 'Add Suffix']]
export const NUMBER_NAMES: [NumberChange, string][] = [['add', 'Add'], ['subtract', 'Subtract'], ['multiply', 'Multiply'], ['divide', 'Divide'], ['remainder', 'Remainder'], ['round', 'Round'], ['roundUp', 'Round Up'], ['roundDown', 'Round Down'], ['abs', 'Absolute Value']]
export const DATE_NAMES: [DateChange, string][] = [['date', 'Date Only'], ['time', 'Time Only'], ['year', 'Year'], ['quarter', 'Quarter of Year'], ['month', 'Month'], ['monthName', 'Name of Month'], ['week', 'Week of Year'], ['day', 'Day'], ['weekday', 'Day of Week'], ['weekdayName', 'Name of Day'], ['hour', 'Hour'], ['minute', 'Minute'], ['startOfMonth', 'Start of Month'], ['endOfMonth', 'End of Month'], ['startOfYear', 'Start of Year']]
export const EXTRACT_NAMES: [Extract, string][] = [['first', 'First Characters'], ['last', 'Last Characters'], ['range', 'Range'], ['before', 'Text Before Delimiter'], ['after', 'Text After Delimiter'], ['between', 'Text Between Delimiters']]
export const ROW_NAMES = { skip: 'Remove Top Rows', skipLast: 'Remove Bottom Rows', keep: 'Keep Top Rows', keepLast: 'Keep Bottom Rows', keepRange: 'Keep Range of Rows' } as const
export const DELIMITER_NAMES: [string, string][] = [[',', 'Comma'], [';', 'Semicolon'], ['\t', 'Tab'], [' ', 'Space'], ['|', 'Vertical bar'], [':', 'Colon']]
export const LOCALES: [string, string][] = ([
  'en-US', 'en-GB', 'en-CA', 'en-AU', 'en-IN', 'de-DE', 'de-AT', 'de-CH', 'fr-FR', 'fr-CA', 'es-ES', 'es-MX', 'it-IT', 'nl-NL', 'pt-BR', 'pt-PT', 'pl-PL', 'cs-CZ', 'sv-SE', 'da-DK', 'nb-NO', 'fi-FI', 'tr-TR', 'ru-RU', 'uk-UA', 'ja-JP', 'zh-CN', 'ko-KR'
]).map((l): [string, string] => [l, name(l)]).sort((a, b) => a[1].localeCompare(b[1]))
function name(l: string): string { try { return new Intl.DisplayNames('en', { type: 'language', languageDisplay: 'standard' }).of(l) ?? l } catch { return l } }

export const needsValue = (c: Pick<Condition, 'test'>): boolean => c.test !== 'blank' && c.test !== 'notBlank'
/** Rounding needs decimals, the rest a number to calculate with; ABS nothing. */
export const needsNumber = (how: NumberChange): boolean => how !== 'abs'

/** Steps whose settings can be changed afterwards. */
export const hasForm = (s: Step): boolean => !['headers', 'demote', 'removeBlank', 'reverse', 'transpose'].includes(s.op)

/** What the form of a step is called. */
export function formTitle(s: Step): string {
  switch (s.op) {
    case 'rows': return ROW_NAMES[s.how]
    case 'distinct': return s.keepDuplicates ? 'Keep Duplicates' : 'Remove Duplicates'
    case 'errors': return s.how === 'keep' ? 'Keep Errors' : 'Remove Errors'
    case 'replaceErrors': return 'Replace Errors'
    case 'select': return 'Choose Columns'
    case 'remove': return 'Remove Columns'
    case 'reorder': return 'Reorder Columns'
    case 'rename': return 'Rename Columns'
    case 'duplicate': return 'Duplicate Column'
    case 'types': return 'Change Type'
    case 'filter': case 'pick': return 'Filter Rows'
    case 'sort': return 'Sort'
    case 'replace': return 'Replace Values'
    case 'text': return 'Format Text'
    case 'number': return 'Calculate'
    case 'date': return 'Date and Time'
    case 'extract': return 'Extract Text'
    case 'split': return 'Split Column'
    case 'merge': return 'Merge Columns'
    case 'fill': return s.up ? 'Fill Up' : 'Fill Down'
    case 'index': return 'Index Column'
    case 'custom': return 'Custom Column'
    case 'conditional': return 'Conditional Column'
    case 'group': return 'Group By'
    case 'pivot': return 'Pivot Column'
    case 'unpivot': return 'Unpivot Columns'
    case 'append': return 'Append Queries'
    case 'join': return 'Merge Queries'
    default: return 'Step'
  }
}

/** Why the step cannot be used as it is filled in; null when it can. */
export function stepProblem(s: Step, columns: QueryColumn[]): string | null {
  const names = columns.map((c) => c.name)
  const fresh = (n: string, except: string[] = []) => (!n.trim() ? 'Type a name for the new column.' : names.includes(n) && !except.includes(n) ? `There is already a column named “${n}”.` : null)
  const some = (l: string[]) => (l.length ? null : 'Choose at least one column.')
  const whole = (n: number | undefined, min: number, what: string) => (Number.isInteger(n) && n! >= min ? null : `${what} has to be a whole number${min ? `, ${min} or more` : ', 0 or more'}.`)
  switch (s.op) {
    case 'rows': return whole(s.count, 0, 'The number of rows') ?? (s.how === 'keepRange' ? whole(s.from, 1, 'The first row') : null)
    case 'select': case 'remove': case 'reorder': case 'replace': case 'replaceErrors': case 'text': case 'fill': case 'date': return some(s.columns)
    case 'number': return some(s.columns) ?? (needsNumber(s.how) && !Number.isFinite(s.by) ? 'Type a number.' : s.how === 'divide' && s.by === 0 ? 'Division by zero is not possible.' : null)
    case 'extract': return some(s.columns) ?? (['first', 'last', 'range'].includes(s.how) ? whole(s.count, 0, 'The number of characters') ?? (s.how === 'range' ? whole(s.start, 0, 'The start') : null)
      : !s.before || (s.how === 'between' && !s.after) ? 'Type the delimiter.' : null)
    case 'rename': {
      if (!s.names.length) return 'Change at least one name.'
      const to = names.map((n) => s.names.find(([f]) => f === n)?.[1] ?? n)
      return to.some((n) => !n.trim()) ? 'A column needs a name.' : new Set(to).size < to.length ? `There would be two columns named “${to.find((n, i) => to.indexOf(n) !== i)}”.` : null
    }
    case 'duplicate': return fresh(s.name)
    case 'types': return s.types.length ? null : 'Choose the type of at least one column.'
    case 'filter': return s.conditions.length ? null : 'Add a condition.'
    case 'pick': return null
    case 'sort': return some(s.keys.map((k) => k.column))
    case 'split': return s.by === 'delimiter' ? (s.delimiter ? null : 'Type the delimiter.') : s.by === 'length' ? whole(s.length, 1, 'The number of characters') : s.positions?.length && s.positions.every((p, i, a) => Number.isInteger(p) && p > (i ? a[i - 1] : 0)) ? null : 'Type positions as rising numbers, such as 3, 8.'
    case 'merge': return s.columns.length < 2 ? 'Choose two or more columns.' : fresh(s.name, s.columns)
    case 'index': return fresh(s.name) ?? (Number.isFinite(s.from) && Number.isFinite(s.step) ? null : 'Type numbers for the start and the increment.')
    case 'custom': return fresh(s.name)
    case 'conditional': return fresh(s.name) ?? (s.rules.length ? null : 'Add a rule.')
    case 'group': {
      const all = [...s.by, ...s.values.map((v) => v.name)]
      return !s.values.length && !s.by.length ? 'Choose what to group by.' : all.some((n) => !n.trim()) ? 'Every new column needs a name.' : new Set(all).size < all.length ? 'Two columns of the result have the same name.' : null
    }
    case 'pivot': return s.column === s.values ? 'Choose two different columns.' : null
    case 'unpivot': return some(s.columns) ?? (!s.attribute.trim() || !s.value.trim() || s.attribute === s.value ? 'Give the two new columns different names.' : null)
    case 'append': return s.queries.length ? null : 'Choose at least one query.'
    case 'join': return !s.query ? 'Choose a query.' : s.left.length && s.left.every(Boolean) && s.right.every(Boolean) ? null : 'Choose the matching columns.'
    default: return null
  }
}

/** A step added behind another of its kind joins it, as in Excel's editor: types, names, sorting. */
export function joined(last: Step | undefined, s: Step): Step | null {
  if (!last || last.label) return null
  if (last.op === 'types' && s.op === 'types' && last.locale === s.locale) return { ...last, types: [...last.types.filter(([n]) => !s.types.some(([m]) => m === n)), ...s.types] }
  if (last.op === 'rename' && s.op === 'rename') {
    const names = last.names.map(([from, to]): [string, string] => [from, s.names.find(([f]) => f === to)?.[1] ?? to])
    return { ...last, names: [...names, ...s.names.filter(([f]) => !last.names.some(([, to]) => to === f))].filter(([a, b]) => a !== b) }
  }
  if (last.op === 'sort' && s.op === 'sort') return { ...last, keys: [...last.keys.filter((k) => !s.keys.some((n) => n.column === k.column)), ...s.keys] }
  if (last.op === 'remove' && s.op === 'remove') return { ...last, columns: [...last.columns, ...s.columns] }
  return null
}
/** Column names in the order they get when `moved` go to a side or one step along. */
export function moved(names: string[], chosen: string[], to: 'left' | 'right' | 'start' | 'end'): string[] {
  const rest = names.filter((n) => !chosen.includes(n)), mine = names.filter((n) => chosen.includes(n))
  if (to === 'start') return [...mine, ...rest]
  if (to === 'end') return [...rest, ...mine]
  const first = to === 'left' ? names.indexOf(mine[0]) - 1 : names.indexOf(mine[mine.length - 1]) + 1 - (mine.length - 1)
  const at = Math.max(0, Math.min(rest.length, first))
  return [...rest.slice(0, at), ...mine, ...rest.slice(at)]
}
export type Shown = Pick<QueryTable, 'columns' | 'rows'>
