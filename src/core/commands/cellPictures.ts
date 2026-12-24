/** Place in Cell and Place over Cells: a picture as the contents of a cell, or as an object above the cells. */
import { cellKey, type CellAddress, type RangeAddress } from '../model/address'
import { pictureOf, pictureValue, type ImageDef } from '../model/types'
import { newId, type Workbook } from '../model/workbook'
import { rectToAnchor } from '../charts/anchor'
import { imageSize } from '../io/imageInfo'
import { localAddress, pictureBytes, pictureUrl } from '../online/pictures'
import { anchorFor, cornersNow, placeAll, sheetAxes } from '../shapes/place'
import { assertWholeArrays } from './arrays'
import type { CmdOpts } from './index'
import { deleteObjects } from './objects'

const origin = (opts?: CmdOpts) => opts?.origin ?? 'user'

/** The picture as cells hold it, and its address there. Throws for formats a cell cannot show. */
export function cellPictureOf(src: string): { src: string; data: string } {
  const p = pictureBytes(src), data = p && pictureUrl(p.data)
  if (!data) throw new Error('This picture cannot be placed in a cell. Use a PNG, JPEG, GIF or BMP picture.')
  return { src: localAddress(data), data }
}

/** Puts pictures into cells, in place of what is there. */
function put(wb: Workbook, sheetId: string, pics: { at: CellAddress; src: string; data: string; alt?: string }[]): void {
  const sheet = wb.getSheet(sheetId)
  if (!sheet || sheet.props.chartSheet) throw new Error('A chart sheet has no cells. Choose a worksheet.')
  for (const p of pics) {
    const at = sheet.mergeAt(p.at.row, p.at.col)?.start ?? p.at
    assertWholeArrays(sheet, { start: at, end: at })
    wb.online.pictures.set(p.src, p.data)
    wb.setCell(sheetId, at.row, at.col, { value: pictureValue({ src: p.src, ...(p.alt ? { alt: p.alt } : {}), sizing: 0 }), styleId: sheet.styleIdAt(at.row, at.col) })
  }
}

/** Insert > Pictures > Place in Cell. */
export function placeInCell(wb: Workbook, sheetId: string, at: CellAddress, pic: { src: string; alt?: string }, opts?: CmdOpts): void {
  const p = cellPictureOf(pic.src)
  wb.transact(opts?.label ?? 'Place picture in cell', () => put(wb, sheetId, [{ at, ...p, alt: pic.alt }]), origin(opts))
}

/**
 * Pictures above the cells go into the cell under their top left corner. `cut`: how a picture that is
 * cropped looks, for a cell shows pictures whole.
 */
export function placeObjectsInCells(wb: Workbook, sheetId: string, ids: string[], cut: Record<string, string> = {}, opts?: CmdOpts): void {
  const sheet = wb.getSheet(sheetId), images = sheet?.props.images.filter((i) => ids.includes(i.id)) ?? []
  if (!sheet || !images.length) throw new Error('Select a picture first.')
  const axes = sheetAxes(sheet), places = new Map(placeAll(sheet.props, axes).map((p) => [p.ref.obj.id, p.place]))
  // Members of a group have the group's corners: their own come from where they are drawn.
  const corner = (i: ImageDef) => (i.group === undefined ? cornersNow(i.anchor, axes) : rectToAnchor(places.get(i.id)!, axes.cols, axes.rows, 1)).from
  const pics = images.map((i) => ({ at: corner(i), ...cellPictureOf(cut[i.id] ?? i.src), alt: i.alt }))
  wb.transact(opts?.label ?? 'Place picture in cell', () => {
    put(wb, sheetId, pics.map((p) => ({ ...p, at: { row: p.at.row, col: p.at.col } })))
    // Its group and the connectors glued to it are put right as well.
    deleteObjects(wb, sheetId, images.map((i) => i.id))
  }, origin(opts))
}

/** The picture a cell itself holds: not the result of a formula, whose cell goes on calculating it. */
export function ownPicture(wb: Workbook, sheetId: string, row: number, col: number): boolean {
  const c = wb.getSheet(sheetId)?.getCell(row, col)
  return !!c && c.formula === undefined && !c.spillParent && !!pictureOf(c.value)
}

/** Pictures in the cells of `ranges` become objects above them, as large as the cells show them. Returns their ids. */
export function placeOverCells(wb: Workbook, sheetId: string, ranges: RangeAddress[], opts?: CmdOpts & { ids?: string[] }): string[] {
  const sheet = wb.getSheet(sheetId)
  if (!sheet) throw new Error(`Unknown sheet ${sheetId}`)
  const axes = sheetAxes(sheet), made: { row: number; col: number; image: ImageDef }[] = [], seen = new Set<number>()
  let z = Math.max(-1, ...[...sheet.props.charts, ...sheet.props.images, ...(sheet.props.shapes ?? [])].map((o, i) => o.z ?? i))
  for (const r of ranges) for (const [a] of sheet.cellsInRange(r)) {
    if (seen.has(cellKey(a.row, a.col)) || !ownPicture(wb, sheetId, a.row, a.col)) continue
    seen.add(cellKey(a.row, a.col))
    const pic = pictureOf(sheet.getValue(a.row, a.col))!, src = wb.online.pictures.get(pic.src), bytes = src && pictureBytes(src)
    if (!src || !bytes || bytes.ext === 'ico') throw new Error('This picture is not there: it could not be read.')
    const m = sheet.mergeAt(a.row, a.col), end = m?.end ?? a
    const x = axes.cols.offset(a.col), y = axes.rows.offset(a.row), w = axes.cols.offset(end.col + 1) - x, h = axes.rows.offset(end.row + 1) - y
    const own = imageSize(bytes.data, `image/${bytes.ext}`) ?? { width: 1, height: 1 }, k = Math.min(w / own.width, h / own.height)
    const box = { w: Math.max(1, own.width * k), h: Math.max(1, own.height * k) }
    const anchor = anchorFor({ anchor: { from: { row: 0, col: 0 }, to: { row: 0, col: 0 } } }, { x: x + Math.max(0, (w - box.w) / 2), y: y + Math.max(0, h - box.h), ...box }, axes, 1, 'move')
    made.push({ row: a.row, col: a.col, image: { id: opts?.ids?.[made.length] ?? newId('image'), src, anchor, ...(pic.alt ? { alt: pic.alt } : {}), z: ++z } })
  }
  if (!made.length) throw new Error('There is no picture in the selected cells. Pictures that a formula shows stay in their cells.')
  wb.transact(opts?.label ?? 'Place picture over cells', () => {
    for (const { row, col } of made) { const styleId = sheet.styleIdAt(row, col); wb.setCell(sheetId, row, col, styleId ? { value: null, styleId } : undefined) }
    wb.setSheetProp(sheetId, 'images', [...sheet.props.images, ...made.map((x) => x.image)])
  }, origin(opts))
  return made.map((x) => x.image.id)
}
