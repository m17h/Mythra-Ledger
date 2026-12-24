/**
 * Drawing objects go with the cells under them, as in Excel ("Cut, copy, and sort inserted objects
 * with their parent cells", on by default there):
 *  - cut and moved cells take every object along that lies on them, also in part;
 *  - copied cells bring copies of them to every place they are pasted (Paste; no choice of Paste Special, not even All) or filled;
 *  - sorted lines take those along that lie wholly on one line, within the sorted range.
 * Objects that do not move with cells ("Don't move or size with cells") stay. Those that size with cells
 * keep their corners on the cells, so they take the size of the cells they arrive on.
 */
import { MAX_COLS, MAX_ROWS, type CellAddress, type RangeAddress } from '../model/address'
import { permits, protectionOf } from '../model/protection'
import type { Sheet } from '../model/sheet'
import { newId, type Workbook } from '../model/workbook'
import { cornersNow, objectTree, sheetAxes, type Axes, type DrawingObject, type ObjectRef } from '../shapes/place'
import type { ObjectAnchor } from '../shapes/types'
import type { ClipboardData } from './index'
import { canCopy, canDelete, copyObjects, deleteObjects, pasteObjects, shiftObjects, type CopiedObjects } from './objects'

/** More copies than this are not what anybody means (a cell with a picture filled down a whole column). */
const MOST_COPIES = 1000

/** Off only in the comparison with the first version of the core (__diff__), where objects stayed. */
export const withCells = { on: true }

const bare = (sheet: Sheet) => !withCells.on || !sheet.props.charts.length && !sheet.props.images.length && !sheet.props.shapes?.length
/** The last cell an object covers: a corner on the edge of a cell is not in it. */
const lastCell = ({ from, to }: ObjectAnchor): CellAddress => ({ row: to.dy || to.row === from.row ? to.row : to.row - 1, col: to.dx || to.col === from.col ? to.col : to.col - 1 })

/** Corners as they are now; the first one always on its own cell, also when that is hidden. */
const cornersOf = (a: ObjectAnchor, axes: Axes): ObjectAnchor => {
  const { to } = cornersNow(a, axes), { from } = a
  return { from, to: to.row < from.row || to.col < from.col ? { ...to, row: Math.max(from.row, to.row), col: Math.max(from.col, to.col) } : to }
}
interface OnCells { ref: ObjectRef; corners: ObjectAnchor }
/** Objects (outermost groups) that move with cells and may be moved, with their corners as they are now. `guarded`: protection counts. */
function movable(sheet: Sheet, axes: Axes, guarded: boolean): OnCells[] {
  if (bare(sheet) || sheet.props.chartSheet) return []
  const shut = guarded ? protectionOf(sheet) : null, closed = shut && !permits(shut, 'allowEditObjects')
  return objectTree(sheet.props).filter((n) => !n.ref.obj.anchor.at && !(closed && n.ref.obj.locked !== false)).map((n) => ({ ref: n.ref, corners: cornersOf(n.ref.obj.anchor, axes) }))
}
function over(sheet: Sheet, range: RangeAddress, guarded: boolean): OnCells[] {
  return movable(sheet, sheetAxes(sheet), guarded).filter(({ corners }) => {
    const { from } = corners, end = lastCell(corners)
    return from.row <= range.end.row && end.row >= range.start.row && from.col <= range.end.col && end.col >= range.start.col
  })
}

/** `a` moved by whole cells; not beyond the edges of the sheet. */
function movedBy(a: ObjectAnchor, dRow: number, dCol: number): ObjectAnchor {
  const at = (p: ObjectAnchor['from']) => ({ ...p, row: Math.max(0, Math.min(MAX_ROWS - 1, p.row + dRow)), col: Math.max(0, Math.min(MAX_COLS - 1, p.col + dCol)) })
  return { ...a, from: at(a.from), to: at(a.to) }
}
const setAnchors = (wb: Workbook, sheetId: string, anchors: ReadonlyMap<string, ObjectAnchor>): void => {
  if (anchors.size) shiftObjects(wb, sheetId, (o: DrawingObject) => anchors.get(o.id) ?? o.anchor)
}

/** Cells were moved (inside the transaction that moves them). */
export function moveCellObjects(wb: Workbook, fromId: string, range: RangeAddress, toId: string, dRow: number, dCol: number, guarded: boolean): void {
  const list = over(wb.getSheet(fromId)!, range, guarded)
  if (!list.length) return
  if (fromId === toId) return setAnchors(wb, toId, new Map(list.map(({ ref }) => [ref.obj.id, movedBy(ref.obj.anchor, dRow, dCol)])))
  // To another sheet: made there anew, except what only Excel could make.
  const ids = list.filter((x) => canCopy(x.ref) && canDelete(x.ref)).map((x) => x.ref.obj.id)
  if (!ids.length || wb.getSheet(toId)!.props.chartSheet) return
  put(wb, toId, copyObjects(wb, fromId, ids), [[dRow, dCol]])
  deleteObjects(wb, fromId, ids)
}

/** What a copy of cells takes along: objects on the copied lines, and how far each is from the copy's first cell. */
export interface ClipObjects { copied: CopiedObjects; places: { id: string; row: number; col: number }[] }
/** The snapshot with the objects on its cells, for pasting as a whole. */
export function withObjects(wb: Workbook, clip: ClipboardData): ClipboardData {
  const sheet = wb.getSheet(clip.sourceSheetId)
  if (!sheet || bare(sheet)) return clip
  const { source, rows, cols } = clip, places: ClipObjects['places'] = []
  const list = over(sheet, source, false).filter((x) => canCopy(x.ref)).filter(({ ref }) => {
    const { from } = ref.obj.anchor
    // With some lines left out (hidden by a filter), an object goes with the line it begins on.
    const row = rows ? rows.indexOf(from.row) : from.row - source.start.row, col = cols ? cols.indexOf(from.col) : from.col - source.start.col
    if ((rows && row < 0) || (cols && col < 0)) return false
    places.push({ id: ref.obj.id, row, col })
    return true
  })
  return list.length ? { ...clip, objects: { copied: copyObjects(wb, sheet.id, list.map((x) => x.ref.obj.id)), places } } : clip
}

/** Copies of `copied` at each distance in rows and columns from the originals. */
function put(wb: Workbook, sheetId: string, copied: CopiedObjects, by: readonly (readonly [number, number])[], own?: (id: string, k: number) => readonly [number, number]): void {
  const tops = copied.items.filter((c) => c.ref.obj.group === undefined || !copied.items.some((x) => x.ref.obj.id === c.ref.obj.group))
  const anchors = new Map<string, ObjectAnchor>()
  by.forEach((d, k) => {
    // Slicers of data that is gone are the one thing that cannot be made anew.
    let made: string[]
    try { made = pasteObjects(wb, sheetId, copied, { by: { x: 0, y: 0 } }, newId('object')) } catch (e) { console.warn('Objects were not pasted:', e); return }
    made.forEach((id, i) => { const o = tops[i].ref.obj, [r, c] = own ? own(o.id, k) : d; anchors.set(id, movedBy(o.anchor, r, c)) })
  })
  setAnchors(wb, sheetId, anchors)
}

/** Copied cells were pasted with their first cell on each of `starts` (inside the paste's transaction). */
export function pasteCellObjects(wb: Workbook, sheetId: string, clip: ClipObjects | undefined, starts: readonly CellAddress[]): void {
  const sheet = wb.getSheet(sheetId)!, shut = wb.guards ? protectionOf(sheet) : null
  if (!clip || sheet.props.chartSheet || starts.length * clip.places.length > MOST_COPIES || (shut && !permits(shut, 'allowEditObjects'))) return
  const place = new Map(clip.places.map((p) => [p.id, p])), from = new Map(clip.copied.items.map((x) => [x.ref.obj.id, x.ref.obj.anchor.from]))
  put(wb, sheetId, clip.copied, starts.map(() => [0, 0]), (id, k) => { const p = place.get(id)!, f = from.get(id)!; return [starts[k].row + p.row - f.row, starts[k].col + p.col - f.col] })
}

/** Cells were filled from `source`: copies on every whole repetition of it. */
export function fillCellObjects(wb: Workbook, sheetId: string, source: RangeAddress, target: RangeAddress): void {
  const sheet = wb.getSheet(sheetId)!
  if (bare(sheet)) return
  const h = source.end.row - source.start.row + 1, w = source.end.col - source.start.col + 1, starts: CellAddress[] = []
  const add = (row: number, col: number) => starts.push({ row: source.start.row + row, col: source.start.col + col })
  for (let i = 1; source.end.row + i * h <= target.end.row && i <= MOST_COPIES + 1; i++) add(i * h, 0)
  for (let i = 1; source.start.row - i * h >= target.start.row && i <= MOST_COPIES + 1; i++) add(-i * h, 0)
  for (let i = 1; source.end.col + i * w <= target.end.col && i <= MOST_COPIES + 1; i++) add(0, i * w)
  for (let i = 1; source.start.col - i * w >= target.start.col && i <= MOST_COPIES + 1; i++) add(0, -i * w)
  if (!starts.length) return
  const clip = withObjects(wb, { sourceSheetId: sheetId, source, cells: [], merges: [] })
  if (clip.objects) pasteCellObjects(wb, sheetId, clip.objects, starts)
}

/** Lines of `body` changed places: `dest` tells where a line went. */
export function sortCellObjects(wb: Workbook, sheetId: string, body: RangeAddress, axis: 'row' | 'col', dest: ReadonlyMap<number, number>, guarded: boolean): void {
  const sheet = wb.getSheet(sheetId)!
  if (bare(sheet)) return
  const x = axis === 'row' ? 'col' : 'row', anchors = new Map<string, ObjectAnchor>()
  for (const { ref, corners: { from, to } } of movable(sheet, sheetAxes(sheet), guarded)) {
    if (from[axis] !== to[axis] || from[x] < body.start[x] || to[x] > body.end[x]) continue
    const d = (dest.get(from[axis]) ?? from[axis]) - from[axis]
    if (d) anchors.set(ref.obj.id, axis === 'row' ? movedBy(ref.obj.anchor, d, 0) : movedBy(ref.obj.anchor, 0, d))
  }
  setAnchors(wb, sheetId, anchors)
}

/** Cells are deleted and others take their place: objects that size with cells go when they lie wholly on them. */
export function deleteCellObjects(wb: Workbook, sheetId: string, range: RangeAddress): void {
  const sheet = wb.getSheet(sheetId)!
  const ids = over(sheet, range, wb.guards).filter(({ ref, corners }) => {
    const { from } = corners, end = lastCell(corners)
    return !ref.obj.anchor.ext && canDelete(ref) && from.row >= range.start.row && end.row <= range.end.row && from.col >= range.start.col && end.col <= range.end.col
  }).map((x) => x.ref.obj.id)
  if (ids.length) deleteObjects(wb, sheetId, ids)
}

/** The last row and column with a cell or an object on it. */
export function lastWithObjects(sheet: Sheet): CellAddress | null {
  const used = sheet.usedRange()?.end, ends = bare(sheet) ? [] : objectTree(sheet.props).map((n) => lastCell(cornersOf(n.ref.obj.anchor, sheetAxes(sheet))))
  const all = used ? [used, ...ends] : ends
  return all.length ? { row: Math.max(...all.map((e) => e.row)), col: Math.max(...all.map((e) => e.col)) } : null
}
