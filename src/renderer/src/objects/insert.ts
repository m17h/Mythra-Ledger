/** Putting new shapes, text boxes, WordArt, controls and pictures of cells on the sheet. */
import { colToLetters, quoteSheetName, type CellAddress } from '@core/model/address'
import type { ImageDef } from '@core/model/types'
import { newId } from '@core/model/workbook'
import { newControl } from '@core/shapes/controls'
import { newWordArt, shapeLabel, newShape, type NewShape } from '@core/shapes/make'
import { anchorFor, sheetAxes, type Place } from '@core/shapes/place'
import type { ControlType, ShapeDef, TextLook } from '@core/shapes/types'
import { objectsCmd as objects } from '../host/cmd'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { gridCtl } from '../grid/controller'
import { fitText } from './measure'
import { attempt, say } from './objectEdit'
import { cellsPng } from '../print/cellsPicture'
import { selectMade, useObjects, type Tool } from './state'

const doc = () => { const d = useDoc.getState(); return { wb: d.workbook, sheetId: d.activeSheetId, sheet: d.workbook.getSheet(d.activeSheetId)!, sel: d.selection } }
export const look = () => { const t = useDoc.getState().workbook.theme; return { theme: t.colors, font: t.minor } }

/** Put a shape on the active sheet and select it. */
export function insertShape(shape: NewShape, at: Place, label: string, tab = true): string {
  const { wb, sheetId } = doc(), id = newId('shape')
  attempt(() => {
    objects.addShape(wb, sheetId, { ...shape, id, ...(at.rot ? { rot: at.rot } : {}), ...(at.flipH ? { flipH: true } : {}), ...(at.flipV ? { flipV: true } : {}) }, at, { label: `Insert ${label.toLowerCase()}` })
    selectMade(sheetId, [id], 'shape')
    if (tab && shape.kind !== 'control') useUi.getState().set({ ribbonTab: 'shapeFormat', ribbonCollapsed: false })
  })
  return id
}
/** The tool behind a name of the gallery. */
export function toolFor(id: string): Tool | null {
  const label = shapeLabel(id)
  if (id === 'freeform' || id === 'scribble') return { kind: id, label }
  const shape = newShape(id)
  return shape && { kind: 'shape', shape, label }
}
export function startTool(tool: Tool | null): void {
  useObjects.getState().select(null)
  useObjects.setState({ tool })
}

/** Middle of what shows of the sheet, for things that are not drawn. */
function middle(w: number, h: number): Place {
  const { sheet, sel } = doc(), axes = sheetAxes(sheet), vp = gridCtl.current?.viewport()
  let x = axes.cols.offset(sel.active.col), y = axes.rows.offset(sel.active.row)
  if (vp) {
    const g = vp.geom, c = g.cols.indexAt(vp.scrollX + g.cols.offset(g.frozenCols) + 1), r = g.rows.indexAt(vp.scrollY + g.rows.offset(g.frozenRows) + 1)
    x = axes.cols.offset(c) + Math.max(8, (vp.width / g.zoom - w) / 2); y = axes.rows.offset(r) + Math.max(8, (vp.height / g.zoom - h) / 3)
  }
  return { x, y, w, h, rot: 0, flipH: false, flipV: false }
}
export function insertWordArt(l: TextLook): void {
  const shape = newWordArt(l), at = middle(500, 90), { size } = fitText({ ...shape, id: '', anchor: { from: { row: 0, col: 0 }, to: { row: 0, col: 0 } } } as ShapeDef, shape.text!, at, look())
  const id = insertShape(shape, middle(size?.w ?? at.w, size?.h ?? at.h), 'WordArt')
  useObjects.setState({ editing: { sheetId: doc().sheetId, id, all: true } })
}

/** Put a picture at the active cell and select it. Like Excel's, it moves with the cells and keeps its size. */
export function addPicture(pic: Pick<ImageDef, 'src' | 'name' | 'source'>, w: number, h: number, label?: string): string {
  const { wb, sheetId, sheet, sel } = doc(), axes = sheetAxes(sheet), id = newId('image')
  const anchor = anchorFor({ anchor: { from: { row: 0, col: 0 }, to: { row: 0, col: 0 } } }, { x: axes.cols.offset(sel.active.col), y: axes.rows.offset(sel.active.row), w, h }, axes, 1, 'move')
  attempt(() => {
    objects.addImage(wb, sheetId, { ...pic, anchor, id }, label ? { label } : undefined)
    selectMade(sheetId, [id], 'image')
    useUi.getState().set({ ribbonTab: 'pictureFormat', ribbonCollapsed: false })
  })
  return id
}
/** Paste the copied cells as a picture; `linked` keeps showing them as they are. */
export async function pasteCellsPicture(linked: boolean): Promise<void> {
  const clip = useUi.getState().clip, { wb } = doc(), from = clip && wb.getSheet(clip.sheetId)
  if (!clip || !from) return
  try {
    const { src, w, h } = await cellsPng(wb, from, clip.range, useDoc.getState().version)
    const abs = (a: CellAddress) => `$${colToLetters(a.col)}$${a.row + 1}`, { start, end } = clip.range
    addPicture({ src, ...(linked ? { source: `${quoteSheetName(from.name)}!${abs(start)}:${abs(end)}` } : {}) }, w, h, linked ? 'Paste linked picture' : 'Paste picture')
  } catch (e) { say(e) }
}
export const controlTool = (type: ControlType, label: string): Tool => ({ kind: 'control', type, label })
export function controlShape(type: ControlType): NewShape & { w: number; h: number } { return newControl(type) }
