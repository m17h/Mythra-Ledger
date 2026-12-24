/**
 * The two implementations the differential suite drives in lockstep: the live `src/core` and the
 * frozen pre-rewrite copy in `src/reference/v1/core`. Both are reached ONLY through their public
 * APIs (Workbook, createEngine, commands), so the live internals are free to change.
 *
 * The reference modules have the same shape as the live ones; TypeScript treats the two Workbook
 * classes as distinct (private members), so the reference bundle is cast to the live types.
 */
import * as liveModel from '../model'
import * as liveEngine from '../engine'
import * as liveCmd from '../commands'
import * as liveFill from '../commands/fill'
import * as liveSpark from '../commands/sparklines'
import * as liveObj from '../commands/objects'
import { withCells } from '../commands/cellObjects'
import { tableUpkeep } from '../commands/tables'
import * as refModel from '../../reference/v1/core/model'
import * as refEngine from '../../reference/v1/core/engine'
import * as refCmd from '../../reference/v1/core/commands'
import * as refFill from '../../reference/v1/core/commands/fill'
import * as refSpark from '../../reference/v1/core/commands/sparklines'
import * as refObj from '../../reference/v1/core/commands/objects'
import { correctFunctions } from './v1Functions'

// Tables following other edits (renamed headers, inserted / deleted table columns, moved and copied
// tables) are newer than the frozen reference, which leaves them alone. They have their own tests
// (commands/tables.test.ts); here the live core must behave like v1 around tables.
tableUpkeep.on = false
// So are objects that go with moved, filled and sorted cells (commands/cellObjects.test.ts, checked against Excel).
withCells.on = false

correctFunctions()

export interface Impl {
  name: 'live' | 'ref'
  Workbook: typeof liveModel.Workbook
  createEngine: typeof liveEngine.createEngine
  cmd: typeof liveCmd
  fill: typeof liveFill
  spark: typeof liveSpark
  obj: typeof liveObj
}

export const LIVE: Impl = {
  name: 'live',
  Workbook: liveModel.Workbook,
  createEngine: liveEngine.createEngine,
  cmd: liveCmd,
  fill: liveFill,
  spark: liveSpark,
  obj: liveObj
}

/**
 * v1 bug, corrected in the live core: duplicating a sheet copied dynamic-array results as plain
 * values, which blocked the copy's own spill (#SPILL!). The frozen v1 command is run here on a
 * source whose spill cells hold no value; its insertSheet rebuild spills source and copy again, so
 * both cores must then agree exactly. Nothing is excused.
 */
const refDuplicateSheet: typeof liveCmd.duplicateSheet = (wb, sheetId, opts) => {
  const cells = wb.getSheet(sheetId)!.cells
  for (const [k, c] of [...cells]) {
    if (!c.spillParent || c.formula !== undefined || c.arrayRange) continue
    if (c.styleId) cells.set(k, { value: null, styleId: c.styleId })
    else cells.delete(k)
  }
  return wb.transact('Duplicate sheet', () => {
    const copy = (refCmd as unknown as typeof liveCmd).duplicateSheet(wb, sheetId, opts)
    repointCharts(wb, wb.getSheet(sheetId)!.name, copy)
    return copy
  }, opts?.origin ?? 'user')
}

/**
 * v1 bug, corrected in the live core: the charts of a duplicated sheet kept plotting the ORIGINAL
 * sheet's cells; in Excel they plot the copy's. Written apart from the live code (plain text), so
 * both cores must still agree exactly.
 */
function repointCharts(wb: Parameters<typeof liveCmd.duplicateSheet>[0], from: string, copy: ReturnType<typeof liveCmd.duplicateSheet>): void {
  if (!copy.props.charts.length) return
  const heads = [`'${from.replace(/'/g, "''")}'!`, ...(/^[A-Za-z_][\w.]*$/.test(from) ? [`${from}!`] : [])]
  const to = `'${copy.name.replace(/'/g, "''")}'!`
  const move = (f: string | undefined) => { const h = f?.endsWith('#REF!') ? undefined : heads.find((x) => f?.startsWith(x)); return h ? to + f!.slice(h.length) : f }
  const next = copy.props.charts.map((c) => ({ ...c, series: c.series.map((s) => { const o = { ...s } as Record<string, unknown>; for (const k of ['name', 'values', 'categories', 'xValues', 'sizes']) if (typeof o[k] === 'string') o[k] = move(o[k] as string); return o as unknown as typeof s }) }))
  if (JSON.stringify(next) !== JSON.stringify(copy.props.charts)) wb.setSheetProp(copy.id, 'charts', next)
}

/**
 * v1 bug, corrected in the live core: a chart corner on deleted lines went to the line before them
 * and kept its offset, and a chart all of whose cells were deleted stayed. In Excel the corner comes to stand
 * where the lines were, and such a chart goes with its cells. Written apart from
 * the live code; both cores must agree exactly.
 */
const refDelete = (axis: 'row' | 'col'): typeof liveCmd.deleteRows => (wb, sheetId, at, count = 1, opts) => {
  const off = axis === 'row' ? 'dy' : 'dx', next = at + count, before = wb.getSheet(sheetId)!.props.charts
  const wrong = before.some((c) => [c.anchor.from, c.anchor.to].some((q) => q[axis] >= at && q[axis] < next) || (c.anchor.from[axis] >= at && c.anchor.to[axis] === next))
  const run = () => (refCmd as unknown as typeof liveCmd)[axis === 'row' ? 'deleteRows' : 'deleteCols'](wb, sheetId, at, count, opts)
  if (!wrong) return run()
  return wb.transact(axis === 'row' ? 'Delete rows' : 'Delete columns', () => {
    run()
    const anchors = new Map(before.map((c) => {
      const { from, to } = c.anchor
      if (from[axis] >= at && (to[axis] < next || (to[axis] === next && !to[off]))) return [c.id, null]
      const put = (q: typeof from) => (q[axis] < at ? q : q[axis] >= next ? { ...q, [axis]: q[axis] - count } : { ...q, [axis]: at, ...(q[off] === undefined ? {} : { [off]: 0 }) })
      return [c.id, { from: put(from), to: put(to) }]
    }))
    wb.setSheetProp(sheetId, 'charts', wb.getSheet(sheetId)!.props.charts.flatMap((c) => { const a = anchors.get(c.id); return a ? [{ ...c, anchor: a }] : [] }))
  }, opts?.origin ?? 'user')
}

/**
 * v1 bug, corrected in the live core: a chart ending exactly where lines were inserted grew by them.
 * In Excel (checked) it stays as it is. Written apart from the live code; both cores must agree exactly.
 */
const refInsert = (axis: 'row' | 'col'): typeof liveCmd.insertRows => (wb, sheetId, at, count = 1, opts) => {
  const off = axis === 'row' ? 'dy' : 'dx', ends = new Set(wb.getSheet(sheetId)!.props.charts.filter(({ anchor: { from, to } }) => from[axis] < at && to[axis] === at && !to[off]).map((c) => c.id))
  const run = () => (refCmd as unknown as typeof liveCmd)[axis === 'row' ? 'insertRows' : 'insertCols'](wb, sheetId, at, count, opts)
  if (!ends.size) return run()
  return wb.transact(axis === 'row' ? 'Insert rows' : 'Insert columns', () => {
    run()
    wb.setSheetProp(sheetId, 'charts', wb.getSheet(sheetId)!.props.charts.map((c) => (ends.has(c.id) ? { ...c, anchor: { ...c.anchor, to: { ...c.anchor.to, [axis]: at } } } : c)))
  }, opts?.origin ?? 'user')
}

export const REF: Impl = {
  name: 'ref',
  Workbook: refModel.Workbook,
  createEngine: refEngine.createEngine,
  cmd: { ...refCmd, duplicateSheet: refDuplicateSheet, deleteRows: refDelete('row'), deleteCols: refDelete('col'), insertRows: refInsert('row'), insertCols: refInsert('col') },
  fill: refFill,
  spark: refSpark,
  obj: refObj
} as unknown as Impl

export type WB = liveModel.Workbook
