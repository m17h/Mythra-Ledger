/** Steps of an action in plain words: for the editor, the question before a first run, and Claude's answer. */
import type { ActionStep, SavedAction } from './types'

type Args = Record<string, unknown>
const LONG = 60
const quote = (v: unknown, max = LONG): string => { const t = String(v ?? ''); return `“${t.length > max ? t.slice(0, max) + '…' : t}”` }
const words = (v: unknown): string => String(v ?? '').replace(/_/g, ' ').replace(/([a-z])([A-Z])/g, (_, a: string, b: string) => `${a} ${b.toLowerCase()}`)
const list = (v: unknown, max = 5): string => { const a = Array.isArray(v) ? v.map(String) : []; return a.length > max ? `${a.slice(0, max).join(', ')} and ${a.length - max} more` : a.join(', ') }
const n = (count: unknown, one: string): string => `${Number(count ?? 1)} ${one}${Number(count ?? 1) === 1 ? '' : 's'}`
const at = (v: unknown): string => (v === '{selection}' ? 'the selection' : v === '{cell}' ? 'the active cell' : String(v ?? ''))
/** "in Sales", for a step that names its sheet. */
const inSheet = (a: Args): string => (a.sheet ? ` on ${a.sheet}` : '')
const obj = (v: unknown): Args => (v && typeof v === 'object' && !Array.isArray(v) ? (v as Args) : {})
const band = (a: Args, from: unknown = a.from, to: unknown = a.to): string => `${a.axis === 'col' ? 'column' : 'row'}${to !== undefined && to !== from ? `s ${from} to ${to}` : ` ${from}`}`

function shown(v: unknown): string {
  if (v && typeof v === 'object') { const o = v as Args; if ('formula' in o) return quote(`=${String(o.formula).replace(/^=/, '')}`); if ('value' in o) return quote(o.value) }
  return v === null || v === '' ? 'nothing' : quote(v)
}
function style(a: Args): string {
  const out: string[] = [], s = obj(a.style), f = obj(s.font), c = obj(s.fill), al = obj(s.alignment)
  for (const k of ['bold', 'italic', 'strike'] as const) if (f[k] !== undefined) out.push(f[k] ? words(k) : `not ${k}`)
  if (f.underline) out.push('underlined')
  if (f.name || f.scheme) out.push(`font ${f.name ?? (f.scheme === 'major' ? 'for headings' : 'for body text')}`)
  if (f.size) out.push(`size ${f.size}`)
  if (f.color) out.push(`text color ${f.color}`)
  if (f.vertAlign) out.push(String(f.vertAlign))
  if (c.color) out.push(`fill ${c.color}`)
  if (c.gradient) out.push('gradient fill')
  if (c.pattern) out.push(`pattern ${words(c.pattern)}`)
  if (s.border) out.push('borders')
  if (s.numberFormat) out.push(`number format ${quote(s.numberFormat, 30)}`)
  if (al.horizontal) out.push(`${words(al.horizontal)}`)
  if (al.vertical) out.push(`${words(al.vertical)} aligned`)
  if (al.wrapText !== undefined) out.push(al.wrapText ? 'wrapped text' : 'no wrapping')
  if (al.indent) out.push(`indent ${al.indent}`)
  if (al.textRotation) out.push(`turned text`)
  if (al.shrinkToFit) out.push('shrink to fit')
  if (s.protection) out.push('protection')
  const clear = Array.isArray(a.clear) && a.clear.length ? `${out.length ? '; ' : ''}without ${a.clear.map((x) => words(String(x).split('.').pop())).join(', ')}` : ''
  return out.join(', ') + clear
}
const ACTIONS_OF_SHEET: Record<string, (a: Args) => string> = {
  add: (a) => `Add a sheet${a.name ? ` named ${quote(a.name)}` : ''}`, rename: (a) => `Rename ${a.sheet ?? 'the sheet'} to ${quote(a.name)}`, delete: (a) => `Delete the sheet ${a.sheet ?? '(the active one)'}`,
  duplicate: (a) => `Copy the sheet ${a.sheet ?? '(the active one)'}`, move: (a) => `Move the sheet ${a.sheet ?? ''} to position ${a.index}`, tab_color: (a) => `${a.color ? `Color the tab ${a.color}` : 'Remove the tab color'}${inSheet(a)}`,
  activate: (a) => `Go to the sheet ${a.sheet ?? ''}`, hide: (a) => `Hide the sheet ${a.sheet ?? ''}`, show: (a) => `Show the sheet ${a.sheet ?? ''}`,
  save_view: (a) => `Keep how the workbook is shown as the view ${quote(a.name)}`, show_view: (a) => `Show the view ${quote(a.name)}`, delete_view: (a) => `Delete the view ${quote(a.name)}`,
  view: (a) => [a.gridlines === undefined ? '' : `${a.gridlines ? 'Show' : 'Hide'} gridlines`, a.headings === undefined ? '' : `${a.headings ? 'Show' : 'Hide'} headings`, a.outlineSymbols === undefined ? '' : `${a.outlineSymbols ? 'Show' : 'Hide'} outline symbols`, a.layout === undefined ? '' : `Show as ${{ normal: 'Normal view', pageLayout: 'Page Layout', pageBreakPreview: 'Page Break Preview' }[String(a.layout)] ?? a.layout}`, a.zoom === undefined ? '' : `Zoom to ${a.zoom}%`].filter(Boolean).join(', ') + inSheet(a)
}
const table = (a: Args) => a.table ?? a.id ?? 'the table'

/** One entry per tool that a step may call (a test compares this list with the one of refs.ts). */
export const DESCRIBE: Record<string, (a: Args) => string> = {
  write_range: (a) => {
    const v = Array.isArray(a.values) ? (a.values as unknown[][]) : [], cells = v.reduce((k, r) => k + (Array.isArray(r) ? r.length : 0), 0)
    return cells === 1 ? `Enter ${shown(v[0][0])} in ${at(a.range)}` : `Enter ${n(cells, 'value')} from ${at(a.range)}: ${v.flat().slice(0, 3).map(shown).join(', ')}${cells > 3 ? ', …' : ''}`
  },
  set_formulas: (a) => { const f = Array.isArray(a.formulas) ? (a.formulas as unknown[][]).flat() : []; return `Enter ${f.length === 1 ? 'the formula' : n(f.length, 'formula') + ', the first'} ${quote(`=${String(f[0] ?? '').replace(/^=/, '')}`)} in ${at(a.range)}` },
  fill: (a) => `Fill ${at(a.range)} from ${at(a.source)}${a.mode && a.mode !== 'copy' ? ' (series)' : ''}${a.what === 'formats' ? ', formats only' : a.what === 'values' ? ', without formats' : ''}`,
  clear_range: (a) => `Clear ${a.what === 'all' ? 'everything' : words(a.what ?? 'contents')} in ${at(a.range)}`,
  format_range: (a) => `Format ${at(a.range)}: ${style(a)}`,
  set_borders: (a) => `${a.preset === 'none' ? 'Remove the borders' : `Borders (${words(a.preset)})`} ${a.preset === 'none' ? 'of' : 'on'} ${at(a.range)}`,
  merge_cells: (a) => (a.mode === 'unmerge' ? `Unmerge ${at(a.range)}` : `Merge ${at(a.range)}${a.mode === 'center' ? ' and center' : a.mode === 'across' ? ', each row by itself' : ''}`),
  insert_delete: (a) => { if (a.range !== undefined) return a.action === 'delete' ? `Delete the cells ${a.range} and move the others ${a.axis === 'col' ? 'left' : 'up'}` : `Insert cells at ${a.range} and move the others ${a.axis === 'col' ? 'right' : 'down'}`; const many = Number(a.count ?? 1); return `${a.action === 'delete' ? 'Delete' : 'Insert'} ${n(many, a.axis === 'col' ? 'column' : 'row')} ${a.action === 'delete' ? 'from' : 'before'} ${a.at}` },
  resize: (a) => `${a.autofit ? 'Fit' : a.size === undefined ? 'Reset the size of' : 'Set the size of'} ${band(a)}${a.size !== undefined && !a.autofit ? ` to ${Math.round(Number(a.size))} pixels` : ''}`,
  hide: (a) => `${a.hidden ? 'Hide' : 'Show'} ${band(a)}`,
  sheet_operation: (a) => (ACTIONS_OF_SHEET[String(a.action)] ?? (() => 'Change a sheet'))(a),
  select_range: (a) => `Select ${at(a.range)}`,
  sort_range: (a) => `Sort ${at(a.range)} by ${(Array.isArray(a.keys) ? (a.keys as Args[]) : []).map((k) => `${k.column ? `column ${k.column}` : `row ${k.row}`}${k.by && k.by !== 'value' ? ` (${words(k.by)})` : ''}${k.descending ? ', descending' : ''}`).join(', then ')}`,
  set_autofilter: (a) => (a.enabled === false ? `Remove the filter of ${at(a.range)}` : `Filter ${at(a.range)}${Object.keys(obj(a.columns)).length ? ` by column ${Object.keys(obj(a.columns)).join(', ')}` : ''}`),
  replace: (a) => `Replace ${quote(a.text, 30)} with ${quote(a.replacement, 30)}${a.range ? ` in ${at(a.range)}` : ' on the whole sheet'}${a.in === 'formulas' ? ', in formulas' : ''}${a.wholeCell ? ', whole cells only' : ''}`,
  freeze_panes: (a) => (a.rows || a.cols ? `${a.split ? 'Split the window after' : 'Freeze'} ${[a.rows ? n(a.rows, 'row') : '', a.cols ? n(a.cols, 'column') : ''].filter(Boolean).join(' and ')}` : 'Unfreeze panes'),
  conditional_format: (a) => (a.action === 'remove' ? 'Remove conditional formatting' : `Conditional formatting on ${at(a.range)}: ${(Array.isArray(a.rules) ? (a.rules as Args[]) : []).map((r) => words(r.type)).join(', ')}`),
  data_validation: (a) => (a.action === 'remove' ? 'Remove data validation' : `Data validation on ${at(a.range)}: ${words(obj(a.data).type)}`),
  defined_name: (a) => (a.action === 'create_from_selection' ? `Create names from ${at(a.range)}` : a.action === 'remove' ? `Delete the name ${a.name}` : `Define the name ${a.name} as ${quote(a.formula)}`),
  table: (a) => {
    switch (a.action) {
      case 'add': return `Make a table of ${at(a.range)}`
      case 'remove': return `Turn ${table(a)} into a normal range`
      case 'set_totals': return `Total of column ${a.column} in ${table(a)}: ${words(a.totalsFunction)}`
      case 'set_formula': return `Fill column ${a.column} of ${table(a)} with ${quote(a.formula)}`
      case 'filter': return a.columns ? `Filter ${table(a)} by ${Object.keys(obj(a.columns)).join(', ')}` : `Clear the filter of ${table(a)}`
      case 'resize': return `Resize ${table(a)} to ${at(a.range)}`
      case 'update': return `Change ${table(a)}: ${Object.entries(obj(a.data)).map(([k, v]) => (k === 'name' ? `name ${v}` : typeof v === 'boolean' ? `${v ? '' : 'no '}${words(k)}` : `${words(k)} ${v ?? 'none'}`)).join(', ')}`
      case 'insert_rows': case 'delete_rows': return `${a.action === 'insert_rows' ? 'Insert' : 'Delete'} ${n(a.count, 'row')} in ${table(a)} at row ${a.at}`
      default: return `${words(a.action).replace(/^./, (c) => c.toUpperCase())} of ${table(a)}${a.column ? `: ${a.column}` : ''}`
    }
  },
  outline: (a) => (a.action === 'group' || a.action === 'ungroup' ? `${a.action === 'group' ? 'Group' : 'Ungroup'} ${band(a)}` : `Outline: ${words(a.action)}${a.level ? ` ${a.level}` : ''}${a.range ? ` ${at(a.range)}` : ''}`),
  subtotal: (a) => (a.action === 'remove' ? `Remove subtotals from ${at(a.range)}` : `Subtotals (${words(a.function ?? 'sum')}) in ${at(a.range)} at each change in column ${a.groupBy}`),
  check_errors: (a) => (a.action === 'ignore' ? `Ignore checks in ${at(a.range)}` : `Fix errors in ${at(a.range)}: ${words(a.fix)}`),
  go_to_special: (a) => `Select ${words(a.kind)}${a.range ? ` in ${at(a.range)}` : ''}`,
  paste_special: (a) => (a.cut ? `Move ${at(a.source)} to ${at(a.range)}` : `Copy ${at(a.source)} to ${at(a.range)}${a.what && a.what !== 'all' ? ` (${words(a.what)})` : ''}${a.operation && a.operation !== 'none' ? `, ${a.operation}` : ''}${a.transpose ? ', transposed' : ''}${a.link ? ', as links' : ''}`),
  advanced_filter: (a) => (a.action === 'clear' ? 'Clear the advanced filter' : `Advanced filter on ${at(a.range)}${a.criteria ? ` with the criteria in ${at(a.criteria)}` : ''}${a.copyTo ? `, copied to ${at(a.copyTo)}` : ''}${a.unique ? ', unique rows only' : ''}`),
  goal_seek: (a) => `Goal Seek: set ${a.cell} to ${a.target} by changing ${a.changing}`,
  data_table: (a) => `Data table in ${at(a.range)}`,
  scenario: (a) => `Scenario: ${words(a.action)}${a.name ? ` ${quote(a.name)}` : ''}`,
  solver: (a) => `Solver: ${a.objective ? `${a.sense === 'min' ? 'smallest' : a.sense === 'value' ? `value ${a.target} for` : 'largest'} ${a.objective} by changing ${a.changing}` : 'solve the saved model'}`,
  forecast_sheet: (a) => `Forecast sheet from ${at(a.range ?? a.values)}`,
  consolidate: (a) => `Consolidate ${n(Array.isArray(a.sources) ? a.sources.length : 0, 'range')} at ${a.at}`,
  analysis_tool: (a) => `Data analysis: ${words(a.tool)}${a.input ? ` of ${at(a.input)}` : ''}`,
  rich_text: (a) => `Formatted text in ${at(a.range)}`,
  cell_style: (a) => (a.action === 'apply' ? `Cell style ${quote(a.name)} on ${at(a.range)}` : `Cell style ${quote(a.name)}: ${words(a.action)}`),
  theme: (a) => `Theme: ${a.theme ?? [typeof a.colors === 'string' ? a.colors : a.colors ? 'own colors' : '', typeof a.fonts === 'string' ? a.fonts : a.fonts ? 'own fonts' : ''].filter(Boolean).join(', ')}`,
  shape: (a) => slicer(a) ?? `${words(a.action).replace(/^./, (c) => c.toUpperCase())} ${a.preset ? words(a.preset) : a.control ? words(a.control) : a.wordArt !== undefined ? 'WordArt' : 'object'}${a.at ? ` at ${a.at}` : ''}`,
  checkbox: (a) => (a.action === 'set' ? `${a.checked ? 'Check' : 'Uncheck'} the boxes in ${at(a.range)}` : `${a.action === 'remove' ? 'Remove the checkboxes from' : 'Checkboxes in'} ${at(a.range)}`),
  comment: (a) => `${words(a.action ?? 'note').replace(/^./, (c) => c.toUpperCase())}${a.range ? ` at ${at(a.range)}` : ''}${a.text ? `: ${quote(a.text)}` : ''}`,
  hyperlink: (a) => (a.target ? `Link ${at(a.range)} to ${quote(a.target)}` : `Remove the link of ${at(a.range)}`),
  recalculate: (a) => (a.mode ? `Calculation: ${words(a.mode)}` : a.iterative ? 'Change iterative calculation' : 'Calculate now'),
  clean_data: (a) => (a.action === 'remove_duplicates' ? `Remove duplicates in ${at(a.range)}${a.columns ? `, comparing column ${list(a.columns)}` : ''}` : a.action === 'flash_fill' ? `Flash Fill at ${at(a.range)}` : `Split the texts of ${at(a.range)} into columns`),
  sparkline: (a) => `${a.action === 'add' ? `Sparklines of ${a.data} in` : a.action === 'clear' ? 'Clear sparklines in' : 'Change sparklines in'} ${at(a.range)}`,
  page_setup: (a) => `Page setup: ${Object.keys(obj(a.data)).map(words).join(', ')}`,
  data_source: (a) => `Refresh data${a.name ? ` of ${quote(a.name)}` : ''}`,
  pivot_table: (a) => `PivotTable ${a.name ?? a.id ?? ''}: ${words(a.action)}${a.source ? ` from ${at(a.source)}` : ''}`,
  chart: (a) => `${a.action === 'add' ? 'Add a chart' : `Chart: ${words(a.action)}`}${a.variant ? ` (${words(a.variant)})` : ''}${a.dataRange ? ` of ${at(a.dataRange)}` : ''}`,
  protection: (a) => `${words(a.action).replace(/^./, (c) => c.toUpperCase())}`
}
/** The shape tool on a slicer or timeline. */
function slicer(a: Args): string | undefined {
  const s = obj(obj(a.data).slicer)
  if (!Object.keys(s).length) return undefined
  const what = a.action === 'add' ? `${s.timeline ? 'Timeline' : 'Slicer'} for ${quote(s.field, 40)} of ${s.table ?? s.pivot}` : `Slicer ${a.id ?? list(a.ids)}`
  const out = [
    s.choose === 'all' ? 'clear its filter' : Array.isArray(s.choose) ? `choose ${list(s.choose.map((x) => quote(x, 30)))}` : '', Array.isArray(s.toggle) ? `switch ${list(s.toggle.map((x) => quote(x, 30)))}` : '',
    s.from !== undefined || s.to !== undefined ? `show ${[s.from ? `from ${s.from}` : '', s.to ? `to ${s.to}` : ''].filter(Boolean).join(' ')}` : '', Array.isArray(s.connect) ? (s.connect.length ? `connect with ${list(s.connect)}` : 'disconnect from all PivotTables') : '', s.overwrite ? 'cells in the way may be replaced' : '',
    ...Object.entries(s).filter(([k]) => !['table', 'pivot', 'field', 'timeline', 'choose', 'toggle', 'from', 'to', 'connect', 'overwrite'].includes(k)).map(([k, v]) => `${words(k).replace(/^./, (c) => c.toLowerCase())} ${typeof v === 'boolean' ? (v ? 'on' : 'off') : v ?? 'none'}`)
  ].filter(Boolean)
  return `${what}${out.length ? `: ${out.join(', ')}` : ''}`
}
const SHEET_IN_TEXT = new Set(['sheet_operation'])

export function describeStep(step: ActionStep): string {
  const f = Object.hasOwn(DESCRIBE, step.tool) ? DESCRIBE[step.tool] : undefined
  if (!f) return step.tool
  const text = f(step.args).trim(), sheet = SHEET_IN_TEXT.has(step.tool) ? '' : inSheet(step.args)
  return (text + sheet).replace(/\s+/g, ' ')
}
export const describeAction = (a: SavedAction): string[] => a.steps.map(describeStep)
