import type { RangeAddress } from '@core/model/address'
import { docOp } from '../host/route'

/** After numbers were typed or got a number format: columns too narrow for them grow, in the same undo step. */
export function fitNumbers(sheetId: string, ranges: RangeAddress[]): void {
  void Promise.resolve(docOp('fitNumbers', { sheetId, ranges })).catch((e) => console.warn('Columns were not fitted', e))
}
