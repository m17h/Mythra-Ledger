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
import { tableUpkeep } from '../commands/tables'
import * as refModel from '../../reference/v1/core/model'
import * as refEngine from '../../reference/v1/core/engine'
import * as refCmd from '../../reference/v1/core/commands'
import * as refFill from '../../reference/v1/core/commands/fill'
import * as refSpark from '../../reference/v1/core/commands/sparklines'
import * as refObj from '../../reference/v1/core/commands/objects'

// Tables following other edits (renamed headers, inserted / deleted table columns, moved and copied
// tables) are newer than the frozen reference, which leaves them alone. They have their own tests
// (commands/tables.test.ts); here the live core must behave like v1 around tables.
tableUpkeep.on = false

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
  return (refCmd as unknown as typeof liveCmd).duplicateSheet(wb, sheetId, opts)
}

export const REF: Impl = {
  name: 'ref',
  Workbook: refModel.Workbook,
  createEngine: refEngine.createEngine,
  cmd: { ...refCmd, duplicateSheet: refDuplicateSheet },
  fill: refFill,
  spark: refSpark,
  obj: refObj
} as unknown as Impl

export type WB = liveModel.Workbook
