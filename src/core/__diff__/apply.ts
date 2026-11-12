/**
 * Apply one generated op to a workbook through the public command API of an implementation.
 * Returns an outcome string ('ok', or 'err: <message>' when the command threw) — both sides must
 * produce the same outcome.
 */
import type { Impl, WB } from './impl'
import { LINE_PATCHES, RESTORE_PATCH, STYLE_PATCHES, type Op, type R } from './ops'
import type { CellStyle, ConditionalFormatRule, RangeAddress } from '../model'

export function toRange(a: R): RangeAddress {
  const r1 = Math.max(0, Math.min(a[0], a[2])), r2 = Math.max(0, Math.max(a[0], a[2]))
  const c1 = Math.max(0, Math.min(a[1], a[3])), c2 = Math.max(0, Math.max(a[1], a[3]))
  return { start: { row: r1, col: c1 }, end: { row: r2, col: c2 } }
}

export interface Side {
  impl: Impl
  wb: WB
}

export function newSide(impl: Impl): Side {
  const wb = new impl.Workbook()
  impl.createEngine(wb)
  return { impl, wb }
}

const sheetAt = (wb: WB, s: number) => wb.sheets[((s % wb.sheets.length) + wb.sheets.length) % wb.sheets.length]

const CF_STYLE: CellStyle = { fill: { color: '#FFC7CE' }, font: { color: '#9C0006' } }

export function applyOp(side: Side, op: Op): string {
  const { impl, wb } = side
  const { cmd } = impl
  try {
    run(impl, wb, cmd, op)
    return 'ok'
  } catch (e) {
    return 'err: ' + (e instanceof Error ? `${e.name === 'Error' ? '' : e.name + ': '}${e.message}` : String(e))
  }
}

function run(impl: Impl, wb: WB, cmd: Impl['cmd'], op: Op): void {
  switch (op.k) {
    case 'undo':
      wb.undo()
      return
    case 'redo':
      wb.redo()
      return
    case 'recalc':
      wb.engine!.rebuild()
      return
    case 'pivotRefresh': {
      const errors = cmd.refreshAllPivots(wb)
      if (Object.keys(errors).length) throw new Error('pivot refresh: ' + Object.values(errors).join(' | '))
      return
    }
    case 'addSheet': {
      cmd.addSheet(wb, op.name, op.at === undefined ? undefined : Math.min(op.at, wb.sheets.length))
      return
    }
    case 'name': {
      const scopeSheetId = op.scope === undefined ? undefined : sheetAt(wb, op.scope).id
      const up = op.name.toUpperCase()
      wb.transact('Define name', () =>
        wb.setNames([...wb.names.filter((n) => !(n.name.toUpperCase() === up && n.scopeSheetId === scopeSheetId)), { name: op.name, formula: op.f, ...(scopeSheetId ? { scopeSheetId } : {}) }])
      )
      return
    }
    case 'unname': {
      const up = op.name.toUpperCase()
      const rest = wb.names.filter((n) => n.name.toUpperCase() !== up)
      if (rest.length !== wb.names.length) wb.transact('Delete name', () => wb.setNames(rest))
      return
    }
  }
  const sheet = sheetAt(wb, op.s)
  const sid = sheet.id
  switch (op.k) {
    case 'set':
      cmd.setCellInput(wb, sid, op.r, op.c, op.v)
      return
    case 'clear':
      cmd.clearRange(wb, sid, toRange(op.a), op.what)
      return
    case 'ins':
    case 'del': {
      const f = op.k === 'ins' ? (op.axis === 'row' ? cmd.insertRows : cmd.insertCols) : op.axis === 'row' ? cmd.deleteRows : cmd.deleteCols
      f(wb, sid, op.at, op.n)
      return
    }
    case 'sort':
      cmd.sortRange(wb, sid, toRange(op.a), op.keys.map((k) => ({ col: k.col, ...(k.desc ? { descending: true } : {}) })), !!op.header)
      return
    case 'move': {
      const to = op.ts < 0 ? sheet : sheetAt(wb, op.ts)
      cmd.moveRange(wb, sid, toRange(op.a), to.id, { row: op.r, col: op.c })
      return
    }
    case 'copy': {
      const to = op.ts < 0 ? sheet : sheetAt(wb, op.ts)
      const clip = cmd.snapshotRange(wb, sid, toRange(op.a))
      cmd.pasteRange(wb, to.id, toRange(op.d), clip, op.mode, !!op.transpose)
      return
    }
    case 'fill':
      if (op.dir === 'down') impl.fill.fillDown(wb, sid, toRange(op.a))
      else impl.fill.fillRight(wb, sid, toRange(op.a))
      return
    case 'autofill':
      impl.fill.autoFill(wb, sid, toRange(op.src), toRange(op.tgt), op.series ? { mode: 'series' } : {})
      return
    case 'merge':
      cmd.mergeCells(wb, sid, toRange(op.a))
      return
    case 'unmerge':
      cmd.unmergeCells(wb, sid, toRange(op.a))
      return
    case 'fmt':
      cmd.formatRange(wb, sid, toRange(op.a), STYLE_PATCHES[op.p % STYLE_PATCHES.length] as CellStyle)
      return
    case 'lineFmt': {
      const line = op.axis === 'row'
        ? { start: { row: op.i, col: 0 }, end: { row: op.i, col: 16_383 } }
        : { start: { row: 0, col: op.i }, end: { row: 1_048_575, col: op.i } }
      cmd.formatRange(wb, sid, line, LINE_PATCHES[op.p % LINE_PATCHES.length] as CellStyle)
      return
    }
    case 'restore':
      if (op.how === 'patch') cmd.formatRange(wb, sid, toRange(op.a), RESTORE_PATCH as CellStyle)
      else cmd.clearRange(wb, sid, toRange(op.a), 'formats')
      return
    case 'size':
      if (op.axis === 'row') cmd.setRowHeights(wb, sid, op.i, op.i, op.px ?? undefined)
      else cmd.setColWidths(wb, sid, op.i, op.i, op.px ?? undefined)
      return
    case 'hide':
      cmd.setHidden(wb, sid, op.axis, op.i, op.i, op.hidden)
      return
    case 'renameSheet':
      cmd.renameSheet(wb, sid, op.name)
      return
    case 'deleteSheet':
      cmd.deleteSheet(wb, sid)
      return
    case 'dupSheet':
      cmd.duplicateSheet(wb, sid)
      return
    case 'moveSheet': {
      const to = op.to % wb.sheets.length
      wb.transact('Move sheet', () => wb.moveSheet(sid, to))
      return
    }
    case 'cf': {
      const rule: ConditionalFormatRule =
        op.rule === 'expr' ? { type: 'expression', formula: op.f, style: CF_STYLE } : { type: 'cellIs', operator: 'greaterThan', values: [op.f], style: CF_STYLE }
      const list = sheet.props.conditionalFormats
      wb.transact('Conditional formatting', () =>
        wb.setSheetProp(sid, 'conditionalFormats', [...list, { id: op.id, ranges: [toRange(op.a)], rules: [rule], priority: list.length + 1 }])
      )
      return
    }
    case 'dv': {
      const list = sheet.props.dataValidations
      wb.transact('Data validation', () =>
        wb.setSheetProp(sid, 'dataValidations', [
          ...list,
          { id: op.id, ranges: [toRange(op.a)], type: op.type, ...(op.type === 'whole' ? { operator: 'between' as const } : {}), formulas: op.f }
        ])
      )
      return
    }
    case 'chart':
      impl.obj.addChart(wb, sid, {
        id: op.id,
        type: 'column',
        series: [{ values: op.vals, ...(op.cats ? { categories: op.cats } : {}), ...(op.name ? { name: op.name } : {}) }],
        anchor: { from: { row: op.at[0], col: op.at[1] }, to: { row: op.at[0] + 6, col: op.at[1] + 4 } }
      })
      return
    case 'spark':
      impl.spark.addSparklines(wb, sid, 'line', op.data, toRange(op.loc))
      return
    case 'table': {
      const range = toRange(op.a)
      const columns: { name: string }[] = []
      for (let c = range.start.col; c <= range.end.col; c++) columns.push({ name: String(sheet.getValue(range.start.row, c) ?? `Column${c - range.start.col + 1}`) })
      const list = sheet.props.tables ?? []
      wb.transact('Format as table', () =>
        wb.setSheetProp(sid, 'tables', [...list.filter((t) => t.name !== op.name), { id: `tbl_${op.name.toLowerCase()}`, name: op.name, range, columns, headerRow: true, totalsRow: false }])
      )
      return
    }
    case 'comment':
      wb.transact('Note', () => wb.setComment(sid, op.r, op.c, { author: 'diff', text: op.text }))
      return
    case 'link':
      wb.transact('Link', () => wb.setHyperlink(sid, op.r, op.c, { target: op.target }))
      return
    case 'cse': {
      const range = toRange(op.a)
      wb.transact('Array formula', () => {
        for (let r = range.start.row; r <= range.end.row; r++)
          for (let c = range.start.col; c <= range.end.col; c++) wb.setCell(sid, r, c, { value: null, formula: op.f, arrayRange: structuredClone(range) })
      })
      return
    }
    case 'pivot': {
      const source = { sheetId: sid, range: toRange(op.a) }
      const { headers } = cmd.readPivotSource(wb, source)
      const dest = sheetAt(wb, op.ts)
      cmd.createPivot(wb, {
        source,
        sheetId: dest.id,
        location: { row: op.at[0], col: op.at[1] },
        rows: [{ field: headers[op.rowField % headers.length] }],
        values: [{ field: headers[op.valField % headers.length], agg: 'sum' }]
      })
      return
    }
  }
}
