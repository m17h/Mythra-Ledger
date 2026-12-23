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

export const REF: Impl = {
  name: 'ref',
  Workbook: refModel.Workbook,
  createEngine: refEngine.createEngine,
  cmd: refCmd,
  fill: refFill,
  spark: refSpark,
  obj: refObj
} as unknown as Impl

export type WB = liveModel.Workbook
