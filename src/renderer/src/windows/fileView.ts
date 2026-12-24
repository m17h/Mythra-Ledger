/** What a window of a file showed, as a view of this app. Apart from fileWindows.ts, because the document store needs it. */
import { sheetView } from '@core/commands/view'
import type { BookWindow, SheetPlace } from '@core/model/types'
import type { Workbook } from '@core/model/workbook'
import type { Selection } from '../state/doc'
import type { WindowView } from './viewState'

const selectionOf = (p: SheetPlace): Selection => { const active = p.active ?? { row: 0, col: 0 }; return { active, ranges: p.ranges?.length ? p.ranges : [{ start: active, end: active }] } }

export function viewFromFile(wb: Workbook, w: BookWindow): WindowView {
  const known = Object.entries(w.sheets).filter(([id]) => wb.getSheet(id)), sheet = w.sheet === undefined ? undefined : wb.getSheet(w.sheet)
  return {
    sheetId: (sheet && !sheet.props.hidden ? sheet : wb.sheets.find((s) => !s.props.hidden) ?? wb.sheets[0]).id,
    selections: Object.fromEntries(known.map(([id, p]) => [id, selectionOf(p)])), scroll: {},
    places: Object.fromEntries(known.filter(([, p]) => p.top || p.corner).map(([id, p]) => [id, { top: p.top, corner: p.corner }])),
    panes: Object.fromEntries(known.flatMap(([id, p]) => (p.pane ? [[id, p.pane]] : []))),
    sheets: Object.fromEntries(known.flatMap(([id, p]) => (p.view ? [[id, sheetView(p.view)]] : []))), ui: {}
  }
}
