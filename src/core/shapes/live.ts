/** What drawing objects show of cells: linked texts, the entries of lists, the values controls are linked to, the items of slicers. Pure TS. */
import { parseSheetRange } from '../model/address'
import { formatCellValue } from '../format'
import type { CellValue } from '../model/types'
import type { Sheet } from '../model/sheet'
import type { Workbook } from '../model/workbook'
import { slicerData, type SlicerData } from '../slicers/state'
import { optionPlaces, type OptionPlace } from './controls'
import { sheetAxes } from './place'

/** By reference as the object has it. */
export interface LiveData { texts: Record<string, string>; lists: Record<string, string[]>; values: Record<string, CellValue>; /** Option buttons by id. */ options: Record<string, OptionPlace>; /** What slicers show, by cache. */ slicers?: Record<string, SlicerData> }
export const NO_LIVE: LiveData = { texts: {}, lists: {}, values: {}, options: {} }
/** More entries than this no list shows. */
const MOST = 5000

const target = (wb: Workbook, sheet: Sheet, ref: string) => {
  const p = parseSheetRange(ref.replace(/^=/, '')), on = p && (p.sheet ? wb.getSheetByName(p.sheet) : sheet)
  return p && on ? { sheet: on, range: p.range } : null
}
/** The text a cell shows; merged cells show that of their first. */
function shown(wb: Workbook, sheet: Sheet, row: number, col: number): string {
  const v = sheet.getValue(row, col)
  return v === null || v === undefined ? '' : formatCellValue(v, wb.styles.get(sheet.styleIdAt(row, col)).numberFormat).text
}
export const hasLive = (sheet: Sheet): boolean => !!sheet.props.shapes?.some((s) => s.textLink || s.control?.cell || s.control?.range || s.slicer)

export function liveData(wb: Workbook, sheet: Sheet): LiveData {
  const out: LiveData = { texts: {}, lists: {}, values: {}, options: sheet.props.shapes?.some((s) => s.control?.type === 'optionButton') ? optionPlaces(sheet.props, sheetAxes(sheet)) : {} }
  const slicers = (sheet.props.shapes ?? []).flatMap((s) => (s.slicer ? [s.slicer.cache] : []))
  if (slicers.length) out.slicers = slicerData(wb, slicers)
  for (const s of sheet.props.shapes ?? []) {
    if (s.textLink && !(s.textLink in out.texts)) {
      const t = target(wb, sheet, s.textLink)
      out.texts[s.textLink] = t ? shown(wb, t.sheet, t.range.start.row, t.range.start.col) : '#REF!'
    }
    const { cell, range } = s.control ?? {}
    if (cell && !(cell in out.values)) { const t = target(wb, sheet, cell); out.values[cell] = t ? t.sheet.getValue(t.range.start.row, t.range.start.col) : null }
    if (range && !(range in out.lists)) {
      const t = target(wb, sheet, range), list: string[] = []
      if (t) for (let r = t.range.start.row; r <= t.range.end.row && list.length < MOST; r++) list.push(shown(wb, t.sheet, r, t.range.start.col))
      out.lists[range] = list
    }
  }
  return out
}
