/**
 * Pointing at cells in another window on the workbook while a formula is written in this one. The
 * window with the formula says when it takes a reference (`canPoint`); a press on a cell of another
 * window then goes there through main, instead of selecting the cell. The formula stays where it is.
 */
import { normalizeRange, type CellAddress } from '@core/model/address'
import { expandForMerges } from '../grid/selection'
import type { PointedCell, Pointing } from '../../../shared/views'
import { canPoint, pointAt } from '../editing/session'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { useViews } from './state'

/** What the other windows are to know: null while no reference can go in. */
export function pointingNow(): Pointing | null {
  const { editing: e, dialog } = useUi.getState()
  if (!e || dialog || !canPoint(e)) return null
  // Once something was typed behind it, the next one is another reference.
  const p = e.point?.end === e.selStart ? e.point : null, sheet = p && useDoc.getState().workbook.getSheet(p.sheetId)
  return { at: p && sheet ? { sheetId: p.sheetId, ...expandForMerges(sheet.props.merges, normalizeRange(p.anchor, p.focus)) } : null }
}

/** A cell was pressed in another window for the formula here. */
export function pointed(cell: PointedCell): void {
  if (pointingNow() && !cell.done && useDoc.getState().workbook.getSheet(cell.sheetId)) pointAt({ row: cell.row, col: cell.col }, cell.extend, cell.sheetId)
}

/** A cell was pressed here for the formula of another window. `done`: the button was let go, typing goes on there. */
export function pointElsewhere(sheetId: string, at: CellAddress, extend: boolean, done = false): void {
  window.api?.views?.point({ sheetId, row: at.row, col: at.col, extend, done })
}

export function installPointing(api: NonNullable<typeof window.api.views>): () => void {
  let told = 'null'
  const tell = () => {
    const now = useViews.getState().count > 1 ? pointingNow() : null, text = JSON.stringify(now)
    if (text === told) return
    told = text
    api.pointing(now)
  }
  const offs = [api.onPointing((pointing) => useViews.setState({ pointing })), api.onPoint(pointed), useUi.subscribe(tell), useViews.subscribe(tell)]
  return () => { for (const off of offs) off() }
}
