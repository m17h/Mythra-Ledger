/**
 * Conditional formatting for the renderer when the document runs on the DocumentHost: results are
 * computed on the host against the whole sheet and shipped with each tile.
 */
import { rangesIntersect, type RangeAddress } from '@core/model/address'
import type { Sheet } from '@core/model/sheet'
import type { CfEvaluator, CfResult } from '../grid/cf'
import type { DocClient } from './client'

class TileCfEvaluator {
  constructor(private client: DocClient, private sheet: Sheet) {}
  get empty(): boolean {
    return this.sheet.props.conditionalFormats.length === 0
  }
  relevant(window: RangeAddress): boolean {
    return this.sheet.props.conditionalFormats.some((f) => f.ranges.some((r) => rangesIntersect(r, window)))
  }
  evaluate(row: number, col: number): CfResult | null {
    return this.client.cfAt(this.sheet.id, row, col)
  }
}

export function tileCfEvaluator(client: DocClient, sheet: Sheet): CfEvaluator {
  return new TileCfEvaluator(client, sheet) as unknown as CfEvaluator
}
