/**
 * Undoable commands for drawing objects (charts and pictures) on a sheet.
 * Each exported command is one undo step.
 */
import type { RangeAddress } from '../model/address'
import { newId, type Workbook } from '../model/workbook'
import type { ChartDef, ChartType, ImageDef } from '../model/types'
import type { Anchor } from '../charts/anchor'
import { chartFromRange, type SeriesLayout } from '../charts/fromRange'
import type { CmdOpts } from './index'

export type ObjectKind = 'chart' | 'image'

export interface ObjectRef {
  kind: ObjectKind
  id: string
}

const origin = (opts?: CmdOpts) => opts?.origin ?? 'user'

function sheetOf(wb: Workbook, sheetId: string) {
  const s = wb.getSheet(sheetId)
  if (!s) throw new Error(`Unknown sheet ${sheetId}`)
  return s
}

/** All objects of a sheet in back-to-front paint order. */
export function sheetObjects(wb: Workbook, sheetId: string): ({ kind: 'chart'; obj: ChartDef } | { kind: 'image'; obj: ImageDef })[] {
  const s = wb.getSheet(sheetId)
  if (!s) return []
  const all: ({ kind: 'chart'; obj: ChartDef } | { kind: 'image'; obj: ImageDef })[] = [
    ...s.props.images.map((obj) => ({ kind: 'image' as const, obj })),
    ...s.props.charts.map((obj) => ({ kind: 'chart' as const, obj }))
  ]
  // Stable: objects without z keep images-then-charts insertion order.
  return all.map((o, i) => ({ o, i })).sort((a, b) => (a.o.obj.z ?? a.i) - (b.o.obj.z ?? b.i) || a.i - b.i).map((x) => x.o)
}

/** Layers taken by objects of the opened file that are only preserved (shapes, slicers …; io/preserve). */
const keptLayers = (wb: Workbook, sheetId: string): number[] =>
  wb.preserved?.sheets.get(sheetId)?.drawing?.anchors.flatMap((a) => (a.kind === 'opaque' ? [a.z] : [])) ?? []

function nextZ(wb: Workbook, sheetId: string): number {
  const objs = sheetObjects(wb, sheetId)
  return Math.max(-1, ...keptLayers(wb, sheetId), ...objs.map((o, i) => o.obj.z ?? i)) + 1
}

export function findObject(wb: Workbook, sheetId: string, id: string): { kind: ObjectKind; obj: ChartDef | ImageDef } | null {
  const s = wb.getSheet(sheetId)
  if (!s) return null
  const c = s.props.charts.find((x) => x.id === id)
  if (c) return { kind: 'chart', obj: c }
  const im = s.props.images.find((x) => x.id === id)
  return im ? { kind: 'image', obj: im } : null
}

const noRoom = (wb: Workbook, sheetId: string) => { if (sheetOf(wb, sheetId).props.chartSheet) throw new Error('A chart sheet holds one chart and nothing else. Choose a worksheet.') }

export function addChart(wb: Workbook, sheetId: string, chart: Omit<ChartDef, 'id'> & { id?: string }, opts?: CmdOpts): string {
  noRoom(wb, sheetId)
  const id = chart.id ?? newId('chart')
  wb.transact(opts?.label ?? 'Insert chart', () => {
    const s = sheetOf(wb, sheetId)
    wb.setSheetProp(sheetId, 'charts', [...s.props.charts, { ...chart, id, z: chart.z ?? nextZ(wb, sheetId) }])
  }, origin(opts))
  return id
}

/** Insert a chart built from a block of cells (Insert › Chart). */
export function insertChartFromRange(wb: Workbook, sheetId: string, range: RangeAddress, type: ChartType | undefined, anchor: Anchor, layout?: Partial<SeriesLayout>, opts?: CmdOpts): string {
  const def = chartFromRange(wb, sheetOf(wb, sheetId), range, type, layout)
  return addChart(wb, sheetId, { ...def, anchor }, opts)
}

/** Without the fields a change took away. */
function given(c: ChartDef): ChartDef {
  const out = { ...c } as unknown as Record<string, unknown>
  for (const k of Object.keys(out)) if (out[k] === undefined) delete out[k]
  return out as unknown as ChartDef
}

export function updateChart(wb: Workbook, sheetId: string, id: string, patch: Partial<Omit<ChartDef, 'id'>>, opts?: CmdOpts): void {
  wb.transact(opts?.label ?? 'Change chart', () => {
    const s = sheetOf(wb, sheetId)
    if (!s.props.charts.some((c) => c.id === id)) throw new Error('Chart not found')
    wb.setSheetProp(sheetId, 'charts', s.props.charts.map((c) => (c.id === id ? given({ ...c, ...patch, id }) : c)))
  }, origin(opts))
}

export function addImage(wb: Workbook, sheetId: string, image: Omit<ImageDef, 'id'> & { id?: string }, opts?: CmdOpts): string {
  if (!/^data:image\/(png|jpe?g|gif|webp|bmp|svg\+xml);base64,/i.test(image.src)) throw new Error('Unsupported picture format')
  noRoom(wb, sheetId)
  const id = image.id ?? newId('image')
  wb.transact(opts?.label ?? 'Insert picture', () => {
    const s = sheetOf(wb, sheetId)
    wb.setSheetProp(sheetId, 'images', [...s.props.images, { ...image, id, z: image.z ?? nextZ(wb, sheetId) }])
  }, origin(opts))
  return id
}

export function updateImage(wb: Workbook, sheetId: string, id: string, patch: Partial<Omit<ImageDef, 'id'>>, opts?: CmdOpts): void {
  wb.transact(opts?.label ?? 'Format picture', () => {
    const s = sheetOf(wb, sheetId)
    if (!s.props.images.some((c) => c.id === id)) throw new Error('Picture not found')
    wb.setSheetProp(sheetId, 'images', s.props.images.map((c) => (c.id === id ? { ...c, ...patch, id } : c)))
  }, origin(opts))
}

/** Move / resize objects (one undo step for all). */
export function setObjectAnchors(wb: Workbook, sheetId: string, anchors: Map<string, Anchor>, opts?: CmdOpts): void {
  if (!anchors.size) return
  wb.transact(opts?.label ?? 'Move object', () => {
    const s = sheetOf(wb, sheetId)
    if (s.props.charts.some((c) => anchors.has(c.id))) wb.setSheetProp(sheetId, 'charts', s.props.charts.map((c) => (anchors.has(c.id) ? { ...c, anchor: anchors.get(c.id)! } : c)))
    if (s.props.images.some((c) => anchors.has(c.id))) wb.setSheetProp(sheetId, 'images', s.props.images.map((c) => (anchors.has(c.id) ? { ...c, anchor: anchors.get(c.id)! } : c)))
  }, origin(opts))
}

export function deleteObjects(wb: Workbook, sheetId: string, ids: string[], opts?: CmdOpts): void {
  if (sheetOf(wb, sheetId).props.chartSheet) throw new Error('The chart is the sheet. Delete the sheet to remove it.')
  const set = new Set(ids)
  wb.transact(opts?.label ?? 'Delete', () => {
    const s = sheetOf(wb, sheetId)
    if (s.props.charts.some((c) => set.has(c.id))) wb.setSheetProp(sheetId, 'charts', s.props.charts.filter((c) => !set.has(c.id)))
    if (s.props.images.some((c) => set.has(c.id))) wb.setSheetProp(sheetId, 'images', s.props.images.filter((c) => !set.has(c.id)))
  }, origin(opts))
}

export type ZOrderAction = 'front' | 'back' | 'forward' | 'backward'

/** Bring to front / send to back (re-numbers z across the sheet's charts and pictures). */
export function reorderObject(wb: Workbook, sheetId: string, id: string, action: ZOrderAction, opts?: CmdOpts): void {
  const order = sheetObjects(wb, sheetId).map((o) => o.obj.id)
  const i = order.indexOf(id)
  if (i < 0) return
  order.splice(i, 1)
  const j = action === 'front' ? order.length : action === 'back' ? 0 : action === 'forward' ? Math.min(order.length, i + 1) : Math.max(0, i - 1)
  order.splice(j, 0, id)
  if (j === i) return
  const z = new Map(order.map((oid, k) => [oid, k]))
  const kept = keptLayers(wb, sheetId)
  if (kept.length) {
    // Our objects keep their layers among the preserved ones; only the moved one passes them.
    const now = sheetObjects(wb, sheetId).map((o, k) => o.obj.z ?? k)
    if (action === 'front' || action === 'back') now.splice(i, 1)
    if (action === 'front') now.push(Math.max(...now, ...kept) + 1)
    if (action === 'back') now.unshift(Math.min(...now, ...kept) - 1)
    order.forEach((oid, k) => z.set(oid, now[k]))
  }
  wb.transact(opts?.label ?? (action === 'front' ? 'Bring to front' : action === 'back' ? 'Send to back' : action === 'forward' ? 'Bring forward' : 'Send backward'), () => {
    const s = sheetOf(wb, sheetId)
    wb.setSheetProp(sheetId, 'charts', s.props.charts.map((c) => ({ ...c, z: z.get(c.id) })))
    wb.setSheetProp(sheetId, 'images', s.props.images.map((c) => ({ ...c, z: z.get(c.id) })))
  }, origin(opts))
}

/** Duplicate an object (offset by one cell's worth of pixels). Returns the new id. */
export function duplicateObject(wb: Workbook, sheetId: string, id: string, anchor: Anchor, opts?: CmdOpts): string | null {
  const found = findObject(wb, sheetId, id)
  if (!found) return null
  const copy = JSON.parse(JSON.stringify(found.obj)) as ChartDef | ImageDef
  copy.anchor = anchor
  delete copy.z
  const newIdFor = newId(found.kind)
  if (found.kind === 'chart') return addChart(wb, sheetId, { ...(copy as ChartDef), id: newIdFor }, { label: 'Duplicate chart', ...opts })
  return addImage(wb, sheetId, { ...(copy as ImageDef), id: newIdFor }, { label: 'Duplicate picture', ...opts })
}
