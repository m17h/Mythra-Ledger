/** Claude's table, outline and subtotal tools: thin wrappers over the same commands the ribbon uses. */
import * as cmd from '../commands'
import { applyAutoFilter } from '../commands/filter'
import { colToLetters, formatRange } from '../model/address'
import { columnIndex, findTable, firstDataRow, lastDataRow, tableAutoFilter, type TableHit } from '../model/tables'
import { summaryBefore } from '../model/outline'
import { tableStyle } from '../model/tableStyles'
import { shownColors } from './auditTools'
import { shownTables } from './protectionTool'
import { index, need, sheetFor, target, validateFormula, type ToolContext, type ToolResult } from './index'
import type { tableRegistry } from './tableSchemas'
import { filterColumns } from './auditSchemas'

const opts = { origin: 'claude' as const }
type TableArgs = ReturnType<typeof tableRegistry.table.schema.parse>
type OutlineArgs = ReturnType<typeof tableRegistry.outline.schema.parse>
type SubtotalArgs = ReturnType<typeof tableRegistry.subtotal.schema.parse>

export function tableTool(ctx: ToolContext, a: TableArgs): ToolResult {
  const wb = ctx.wb
  if (a.action === 'list') return { items: shownTables(wb, sheetFor(ctx, a.sheet)) }
  const describe = (id: string, message: string): ToolResult => {
    const { sheet, table } = findTable(wb, id)!
    return { message, id, name: table.name, sheet: sheet.name, range: formatRange(table.range) }
  }
  const style = (name: string | null | undefined) => {
    if (name && !tableStyle(name, undefined, wb.props.tableStyles)) throw new Error(`Unknown table style "${name}". Use TableStyleLight1-21, TableStyleMedium1-28, TableStyleDark1-11${wb.props.tableStyles?.some((s) => s.table) ? `, ${wb.props.tableStyles.filter((s) => s.table).map((s) => s.name).join(', ')}` : ''} or null.`)
  }
  /** Everything in `data`; the table exists already. */
  const applyData = (id: string, data: NonNullable<TableArgs['data']>) => {
    const { name, columns, ...options } = data
    style(options.styleName)
    const now = () => findTable(wb, id)!.table
    if (columns && columns.length !== now().columns.length) throw new Error('data.columns must have one entry per table column; use insert_columns / delete_columns or resize to change their number.')
    if (name !== undefined && name !== now().name) cmd.renameTable(wb, id, name, opts)
    if (Object.keys(options).length) cmd.setTableOptions(wb, id, options, opts)
    if (!columns) return
    const names = columns.map((c, i) => c.name?.trim() ?? now().columns[i].name)
    if (new Set(names.map((n) => n.toLowerCase())).size !== names.length) throw new Error('Column names must be unique.')
    // Through temporary names, so that two columns can swap theirs.
    const renamed = names.map((n, i) => (n !== now().columns[i].name ? i : -1)).filter((i) => i >= 0)
    const clash = renamed.some((i) => now().columns.some((c, k) => k !== i && c.name.toLowerCase() === names[i].toLowerCase()))
    if (clash) for (const i of renamed) cmd.renameTableColumn(wb, id, i, `~swap ${i}~`, opts)
    for (const i of renamed) cmd.renameTableColumn(wb, id, i, names[i], opts)
    columns.forEach((c, i) => {
      if (c.calculatedFormula !== undefined) cmd.setCalculatedColumn(wb, id, i, validateFormula(wb, c.calculatedFormula), opts)
      if (c.totalsFunction !== undefined || c.totalsFormula !== undefined) cmd.setTotalsFunction(wb, id, i, c.totalsFunction ?? 'custom', c.totalsFormula && validateFormula(wb, c.totalsFormula), opts)
    })
  }

  if (a.action === 'add') {
    const { s, r } = target(ctx, need(a.range, 'range'), a.sheet)
    style(a.data?.styleName)
    const id = cmd.createTable(wb, s.id, r, { headers: a.hasHeaders, name: a.data?.name, ...opts })
    if (a.data) applyData(id, a.data)
    return describe(id, 'Added table')
  }

  const key = need(a.id ?? a.table, 'id or table')
  const hit: TableHit | undefined = findTable(wb, key)
  if (!hit) throw new Error(`Table not found: ${key}. Use action "list".`)
  const { sheet, table } = hit
  const id = table.id
  const col = (name: string) => {
    const i = columnIndex(table, name)
    if (i < 0) throw new Error(`Table ${table.name} has no column "${name}". Columns: ${table.columns.map((c) => c.name).join(', ')}`)
    return i
  }
  const c0 = table.range.start.col
  switch (a.action) {
    case 'update': {
      if (a.range) cmd.resizeTable(wb, id, target(ctx, a.range, sheet.name).r, opts)
      applyData(id, need(a.data, 'data'))
      return describe(id, 'Updated table')
    }
    case 'remove': cmd.convertTableToRange(wb, id, opts); return { message: `Converted ${table.name} to a range; its cells were kept`, id, sheet: sheet.name }
    case 'resize': {
      const to = target(ctx, need(a.range, 'range'), a.sheet ?? sheet.name)
      if (to.s.id !== sheet.id) throw new Error('A table cannot move to another sheet.')
      cmd.resizeTable(wb, id, to.r, opts)
      return describe(id, 'Resized table')
    }
    case 'rename_column': cmd.renameTableColumn(wb, id, col(need(a.column, 'column')), need(a.name, 'name'), opts); return describe(id, 'Renamed column')
    case 'set_totals': {
      const fn = a.totalsFunction ?? (a.formula ? 'custom' : undefined)
      cmd.setTotalsFunction(wb, id, col(need(a.column, 'column')), need(fn, 'totalsFunction'), a.formula && validateFormula(wb, a.formula), opts)
      return describe(id, 'Updated total row')
    }
    case 'set_formula': cmd.setCalculatedColumn(wb, id, col(need(a.column, 'column')), validateFormula(wb, need(a.formula, 'formula')), opts); return describe(id, 'Filled calculated column')
    case 'insert_rows': cmd.insertTableRows(wb, id, a.at === undefined ? lastDataRow(table) + 1 : a.at - 1, a.count, opts); return describe(id, `Inserted ${a.count} table row(s)`)
    case 'delete_rows': {
      const at = need(a.at, 'at') - 1
      if (at < firstDataRow(table) || at + a.count - 1 > lastDataRow(table)) throw new Error(`Data rows of ${table.name} are ${firstDataRow(table) + 1} to ${lastDataRow(table) + 1}.`)
      cmd.deleteTableRows(wb, id, at, at + a.count - 1, opts)
      return describe(id, `Deleted ${a.count} table row(s)`)
    }
    case 'insert_columns': cmd.insertTableColumns(wb, id, a.before === undefined ? table.range.end.col + 1 : c0 + col(a.before), a.count, { ...opts, names: a.name ? [a.name] : undefined }); return describe(id, `Inserted ${a.count} table column(s)`)
    case 'delete_columns': { const i = c0 + col(need(a.column, 'column')); cmd.deleteTableColumns(wb, id, i, i + a.count - 1, opts); return describe(id, `Deleted ${a.count} table column(s)`) }
    case 'filter': {
      const columns = Object.fromEntries(Object.entries(filterColumns.parse(a.columns ?? {})).map(([name, f]) => [c0 + col(name), shownColors(wb, f)]))
      if (a.columns && !table.headerRow) throw new Error('Turn the header row on to filter this table.')
      applyAutoFilter(wb, sheet.id, a.columns ? { ...tableAutoFilter(table), columns } : undefined, 'Filter', id, 'claude')
      return describe(id, a.columns ? 'Filtered table' : 'Cleared table filter')
    }
  }
}

export function outlineTool(ctx: ToolContext, a: OutlineArgs): ToolResult {
  const wb = ctx.wb
  const at = a.range ? target(ctx, a.range, a.sheet) : undefined
  const s = at?.s ?? sheetFor(ctx, a.sheet)
  const lines = () => {
    const axis = need(a.axis, 'axis')
    const from = index(need(a.from, 'from'), axis)
    const to = a.to === undefined ? from : index(a.to, axis)
    if (to < from) throw new Error('to must not be before from.')
    return { axis, from, to }
  }
  const list = (): ToolResult => {
    const out = (axis: 'row' | 'col') => cmd.outlineGroups(s, axis).map((g) => ({ from: axis === 'row' ? g.start + 1 : colToLetters(g.start), to: axis === 'row' ? g.end + 1 : colToLetters(g.end), level: g.level, collapsed: !!g.collapsed }))
    return { sheet: s.name, rows: out('row'), columns: out('col'), summaryAbove: summaryBefore(s.props, 'row'), summaryLeft: summaryBefore(s.props, 'col') }
  }
  switch (a.action) {
    case 'list': return list()
    case 'group': { const l = lines(); cmd.groupLines(wb, s.id, l.axis, l.from, l.to, opts); break }
    case 'ungroup': { const l = lines(); cmd.ungroupLines(wb, s.id, l.axis, l.from, l.to, opts); break }
    case 'collapse': case 'expand': cmd.setDetail(wb, s.id, need(at, 'range').r, a.action === 'expand', opts); break
    case 'level': for (const axis of a.axis ? [a.axis] : (['row', 'col'] as const)) cmd.showOutlineLevel(wb, s.id, axis, need(a.level, 'level'), opts); break
    case 'auto': cmd.autoOutline(wb, s.id, at?.r, opts); break
    case 'clear': cmd.clearOutline(wb, s.id, at?.r, opts); break
    case 'settings': cmd.setOutlineSettings(wb, s.id, { summaryAbove: a.summaryAbove, summaryLeft: a.summaryLeft }, opts); break
  }
  return { message: `Outline: ${a.action}`, ...list() }
}

export function subtotalTool(ctx: ToolContext, a: SubtotalArgs): ToolResult {
  const { s, r } = target(ctx, a.range, a.sheet)
  if (a.action === 'remove') {
    const left = cmd.removeSubtotals(ctx.wb, s.id, r, opts)
    if (!left) throw new Error('There are no subtotals in this range.')
    return { message: 'Removed subtotals', sheet: s.name, range: formatRange(left) }
  }
  const col = (l: string) => {
    const c = index(l, 'col')
    if (c < r.start.col || c > r.end.col) throw new Error(`Column ${l} is outside the range.`)
    return c
  }
  const range = cmd.addSubtotals(ctx.wb, s.id, r, { groupBy: col(need(a.groupBy, 'groupBy')), fn: a.function, columns: need(a.columns, 'columns').map(col), replace: a.replace, pageBreaks: a.pageBreaks, summaryBelow: a.summaryBelow }, opts)
  return { message: 'Added subtotals', sheet: s.name, range: formatRange(range) }
}
