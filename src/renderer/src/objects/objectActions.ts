/**
 * UI commands for charts, pictures and sparklines (Insert tab, contextual tabs, context menus,
 * keyboard on a selected object). Registered after the core actions; 'insert.chart' replaces the
 * old placeholder.
 */
import type { RangeAddress } from '@core/model/address'
import type { ChartDef, ChartSeries, ChartType, ImageDef, SparklineGroup, SparklineType } from '@core/model/types'
import type { Workbook } from '@core/model/workbook'
import type { Sheet } from '@core/model/sheet'
import type { SeriesLayout } from '@core/charts/fromRange'
import { anchorAt, anchorRect, rectToAnchor } from '@core/charts/anchor'
import { DEFAULT_CHART_H, DEFAULT_CHART_W, chartDataRange, chartFromRange, seriesByColumns } from '@core/charts/fromRange'
import { parseSheetRange } from '@core/model/address'
import { objectsCmd as objects } from '../host/cmd'
import { newId } from '@core/model/workbook'
import { after, docQuery, type Maybe } from '../host/route'
import { hostFor } from '../host/current'
import type * as objectTypes from '@core/commands/objects'
import { sparklinesCmd } from '../host/cmd'
const { clearSparklines, groupsInRanges, updateSparklineGroups } = sparklinesCmd
import { imageSize, imageSizeProblem, targetImageSize } from '@core/io/imageInfo'
import { getCommand, register, type CommandDef } from '../commands/registry'
import { useDoc } from '../state/doc'
import { useUi, modKey, type MenuItem } from '../state/ui'
import { dataRegion } from '../commands/actions'
import { focusGrid, gridCtl, revealCell } from '../grid/controller'
import { useObjects, selectedObject } from './state'
import { deleteSelectedElement, dressed, editChart, insertPivotChart, openFormat, registerChartActions, stepElement } from '../charts/chartActions'
import { keepLooks, plainVariant, retype } from '../charts/chartData'
import { elementGroups } from '../charts/elementMenu'
import { currentChart, selectElement, shownChart, useCharts } from '../charts/state'
import { useTemplates } from '../charts/templates'
import { cellPivot, type PivotHit } from '../analysis/pivotCalls'
import { elementName, parseElement } from '@core/charts/edit'
import { variantById, VARIANT_GROUPS, VARIANTS, type VariantGroup } from '@core/charts/variants'

function doc() {
  const d = useDoc.getState()
  return { wb: d.workbook, sheetId: d.activeSheetId, sheet: d.workbook.getSheet(d.activeSheetId)!, sel: d.selection }
}

function msg(text: string): void {
  void useUi.getState().showMessage('Mythra Ledger', text)
}

function geometry() {
  const vp = gridCtl.current?.viewport()
  return vp ? vp.geom : null
}

/** Anchor for a new object of w×h (zoom-1 px) with its top-left at a cell. */
function anchorFor(row: number, col: number, w: number, h: number) {
  const g = geometry()
  if (g) return anchorAt(row, col, w, h, g.cols, g.rows, g.zoom)
  // No grid mounted (tests): approximate with default sizes.
  const s = doc().sheet
  return { from: { row, col, dx: 0, dy: 0 }, to: { row: row + Math.ceil(h / s.props.defaultRowHeight), col: col + Math.ceil(w / s.props.defaultColWidth), dx: 0, dy: 0 } }
}

function selectAndShow(sheetId: string, id: string, kind: 'chart' | 'image', tab?: 'chartDesign' | 'pictureFormat'): void {
  useObjects.getState().select({ sheetId, id, kind })
  if (tab) useUi.getState().set({ ribbonTab: tab as never, ribbonCollapsed: false })
}

/** Where a chart for `range` goes: to the right of the data, like Excel's placement near the source. */
function chartPlacement(range: RangeAddress | null): { row: number; col: number } {
  const { sel } = doc()
  if (!range) return { row: sel.active.row, col: sel.active.col + 1 }
  return { row: range.start.row, col: range.end.col + 2 }
}

export interface InsertChartOptions {
  type?: ChartType
  stacked?: ChartDef['stacked']
  range?: RangeAddress | null
  extra?: Partial<ChartDef>
  /** Subtype (core/charts/variants.ts) or saved template. */
  variant?: string
  template?: string
  /** Combo: type and axis per series, where the user chose them. */
  mix?: Record<number, Pick<ChartSeries, 'chartType' | 'secondaryAxis'>>
  /** The PivotTable to show; without a range the one under the active cell. */
  pivot?: PivotHit
}
const mixIn = (series: ChartSeries[], mix: InsertChartOptions['mix']): ChartSeries[] => (mix ? series.map((s, i) => (mix[i] ? { ...s, chartType: mix[i].chartType, secondaryAxis: mix[i].secondaryAxis || undefined } : s)) : series)

/**
 * Series layout (and, without a type, the recommended type) for a block, from the WHOLE document:
 * on the DocumentHost when it runs (the replica holds only some tiles), else locally.
 */
export function chartDef(wb: Workbook, src: Sheet, range: RangeAddress, type?: ChartType, opts?: Partial<SeriesLayout>): Maybe<ReturnType<typeof chartFromRange>> {
  if (!hostFor(wb)) return chartFromRange(wb, src, range, type, opts)
  return docQuery<ReturnType<typeof chartFromRange>>('chartFromRange', { sheetId: src.id, range, type, opts })
}

/** Insert a chart from the selection (or its current region), or of the PivotTable there. Returns the chart id, or null when it cannot be made. */
export function insertChart(opts: InsertChartOptions = {}): string | null {
  const { wb, sheetId, sheet } = doc()
  const hit = opts.pivot ?? (opts.range === undefined ? cellPivot() : null)
  if (hit) return insertPivotChart(hit, opts)
  const template = opts.template ? useTemplates.getState().list.find((t) => t.id === opts.template) : undefined
  const type = opts.type ?? (opts.variant ? variantById(opts.variant)?.type : undefined) ?? template?.chart.type
  // The id is chosen here so it is known before the (possibly asynchronous) insert lands.
  const id = newId('chart')
  const place = (range: RangeAddress | null, def: ReturnType<typeof chartFromRange> | { type: ChartType; series: [] }) => {
    if (doc().wb !== wb) return // the document was replaced meanwhile
    const at = chartPlacement(range)
    const anchor = anchorFor(at.row, at.col, DEFAULT_CHART_W, DEFAULT_CHART_H)
    const made = dressed(def, opts)
    objects.addChart(wb, sheetId, { ...made, series: mixIn(made.series, opts.mix), ...opts.extra, anchor, id })
    selectAndShow(sheetId, id, 'chart', 'chartDesign')
    revealCell(anchor.to)
    revealCell(anchor.from)
  }
  const range$ = opts.range !== undefined ? opts.range : hostFor(wb) ? docQuery<RangeAddress | null>('dataRegion') : dataRegion()
  void after(range$, (range) => range
    ? after(chartDef(wb, sheet, range, type), (def) => place(range, def))
    : place(range, { type: type ?? 'column', series: [] }))
  return id
}

function bytesToDataUrl(mime: string, bytes: Uint8Array): Promise<string> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader()
    reader.onload = () => resolve(String(reader.result))
    reader.onerror = () => reject(reader.error ?? new Error('Could not read the picture'))
    reader.readAsDataURL(new Blob([bytes as BlobPart], { type: mime }))
  })
}

function loadImage(src: string): Promise<HTMLImageElement> {
  return new Promise((resolve, reject) => {
    const img = new Image()
    img.onload = () => resolve(img)
    img.onerror = () => reject(new Error('The picture could not be opened. It may be damaged or in an unsupported format.'))
    img.src = src
  })
}

/**
 * Turn picked bytes into a stored picture. Dimensions come from the file header BEFORE decoding:
 * oversized bitmaps are refused, large ones are decoded straight to a smaller size, and formats
 * that cannot be saved in .xlsx (WebP, BMP, SVG) are converted to PNG.
 */
export async function preparePicture(mime: string, data: Uint8Array): Promise<{ src: string; width: number; height: number }> {
  const size = imageSize(data, mime)
  const problem = imageSizeProblem(size)
  if (problem) throw new Error(problem)
  const target = targetImageSize(size!)
  const keep = /^image\/(png|jpeg|gif)$/.test(mime) && target.width === size!.width && target.height === size!.height
  if (keep) return { src: await bytesToDataUrl(mime, data), width: size!.width, height: size!.height }
  const blob = new Blob([data as BlobPart], { type: mime })
  let source: CanvasImageSource
  let close = () => {}
  try {
    // Decode at the reduced size where supported (never materialises the full bitmap twice).
    const bmp = await createImageBitmap(blob, { resizeWidth: target.width, resizeHeight: target.height, resizeQuality: 'high' })
    source = bmp
    close = () => bmp.close()
  } catch {
    const url = URL.createObjectURL(blob)
    try {
      source = await loadImage(url)
    } finally {
      setTimeout(() => URL.revokeObjectURL(url), 0)
    }
  }
  const canvas = document.createElement('canvas')
  canvas.width = target.width
  canvas.height = target.height
  canvas.getContext('2d')!.drawImage(source, 0, 0, target.width, target.height)
  close()
  const src = mime === 'image/jpeg' ? canvas.toDataURL('image/jpeg', 0.92) : canvas.toDataURL('image/png')
  canvas.width = canvas.height = 0
  return { src, width: target.width, height: target.height }
}

/** Insert › Pictures › This Device. */
export async function insertPicture(): Promise<void> {
  const pick = window.api?.files?.pickImage
  if (!pick) return msg('Inserting pictures is not available here.')
  // Main-process refusals arrive as "Error invoking remote method 'files:pick-image': Error: …".
  const clean = (e: unknown) => (e instanceof Error ? e.message : String(e)).replace(/^Error invoking remote method '[^']*': (Error: )?/, '')
  let file: Awaited<ReturnType<typeof pick>>
  let prepared: Awaited<ReturnType<typeof preparePicture>>
  try {
    file = await pick()
    if (!file) return
    prepared = await preparePicture(file.mime, file.data)
  } catch (e) {
    return msg(clean(e))
  }
  const { src, width, height } = prepared
  let w = width
  let h = height
  // Fit inside ~60% of the visible grid, never upscale.
  const vp = gridCtl.current?.viewport()
  const zoom = vp?.geom.zoom ?? 1
  const maxW = Math.max(120, ((vp?.width ?? 900) * 0.6) / zoom)
  const maxH = Math.max(90, ((vp?.height ?? 600) * 0.6) / zoom)
  const k = Math.min(1, maxW / w, maxH / h)
  w = Math.round(w * k)
  h = Math.round(h * k)
  const { wb, sheetId, sel } = doc()
  const id = newId('image')
  objects.addImage(wb, sheetId, { src, name: file.name, anchor: anchorFor(sel.active.row, sel.active.col, w, h), id })
  selectAndShow(sheetId, id, 'image', 'pictureFormat')
}

export function openChartDialog(sheetId: string, chartId: string | undefined, page: 'type' | 'data' = 'type'): void {
  useUi.getState().openDialog({ type: 'chart', sheetId, chartId, page })
}

/** The selected chart (on the active sheet) or null. */
export function selectedChart(): { sheetId: string; chart: ChartDef } | null {
  const s = selectedObject()
  return s && s.kind === 'chart' ? { sheetId: s.sheetId, chart: s.obj as ChartDef } : null
}

function withChart(fn: (sheetId: string, chart: ChartDef) => void): void {
  const c = selectedChart()
  if (c) fn(c.sheetId, c.chart)
}

export function updateSelectedChart(patch: Partial<ChartDef>, label: string): void {
  withChart((sheetId, chart) => objects.updateChart(doc().wb, sheetId, chart.id, patch, { label }))
}

/**
 * A chart with its series rebuilt from a data-range reference (Select Data / Switch Row/Column).
 * Returns the error text when the range is unusable. Pure apart from reading the workbook.
 */
export function chartWithRange(wb: ReturnType<typeof doc>['wb'], hostSheetId: string, chart: ChartDef, rangeText: string, byColumns?: boolean): Maybe<ChartDef | string> {
  const p = parseSheetRange(rangeText.replace(/^=/, '').trim())
  if (!p) return 'The reference is not valid.'
  const src = p.sheet ? wb.getSheetByName(p.sheet) : wb.getSheet(hostSheetId)
  if (!src) return `Sheet "${p.sheet}" does not exist.`
  return after(chartDef(wb, src, p.range, chart.type, byColumns === undefined ? {} : { byColumns }), (def) => withSeries(chart, def))
}

function withSeries(chart: ChartDef, def: ReturnType<typeof chartFromRange>): ChartDef | string {
  if (!def.series.length) return 'That range has no data to plot.'
  // The formatting of the series stays, by position.
  const series = keepLooks(chart.series, def.series).map((s, i) => (chart.type === 'combo' && chart.series[i]?.chartType ? { ...s, chartType: chart.series[i].chartType, ...(chart.series[i].secondaryAxis ? { secondaryAxis: true } : {}) } : s))
  return { ...chart, series }
}

export function setChartData(sheetId: string, chart: ChartDef, rangeText: string, byColumns?: boolean): Maybe<string | null> {
  const { wb } = doc()
  return after(chartWithRange(wb, sheetId, chart, rangeText, byColumns), (next) => {
    if (typeof next === 'string') return next
    if (doc().wb !== wb) return null
    objects.updateChart(wb, sheetId, chart.id, { series: next.series }, { label: 'Select data' })
    return null
  })
}

export function chartRangeText(chart: ChartDef): string {
  const r = chartDataRange(chart)
  if (!r) return ''
  const a = (x: { row: number; col: number }) => `$${colLetters(x.col)}$${x.row + 1}`
  const name = r.sheet ? (/^[A-Za-z_][A-Za-z0-9_.]*$/.test(r.sheet) ? r.sheet : `'${r.sheet.replace(/'/g, "''")}'`) + '!' : ''
  return `=${name}${a(r.range.start)}:${a(r.range.end)}`
}

function colLetters(c: number): string {
  let s = ''
  let n = c + 1
  while (n > 0) {
    const m = (n - 1) % 26
    s = String.fromCharCode(65 + m) + s
    n = Math.floor((n - 1) / 26)
  }
  return s
}

export const CHART_TYPE_LABELS: Record<ChartType, string> = {
  column: 'Column',
  bar: 'Bar',
  line: 'Line',
  area: 'Area',
  pie: 'Pie',
  doughnut: 'Doughnut',
  scatter: 'X Y (Scatter)',
  bubble: 'Bubble',
  radar: 'Radar',
  stock: 'Stock',
  combo: 'Combo',
  pieOfPie: 'Pie of Pie',
  barOfPie: 'Bar of Pie',
  surface: 'Surface (Contour)',
  histogram: 'Histogram',
  pareto: 'Pareto',
  boxWhisker: 'Box & Whisker',
  waterfall: 'Waterfall',
  treemap: 'Treemap',
  sunburst: 'Sunburst',
  funnel: 'Funnel'
}

/** Every subtype by group, as menu items. */
export function chartTypeMenu(apply: (variant: string) => void, groups: readonly VariantGroup[] = VARIANT_GROUPS, refused?: ReadonlySet<ChartType>): MenuItem[] {
  return groups.flatMap((g): MenuItem[] => {
    const list = VARIANTS.filter((v) => v.group === g && !refused?.has(v.type)).map((v): MenuItem => ({ label: v.label, action: () => apply(v.id) }))
    return !list.length ? [] : list.length === 1 ? list : [{ label: g, submenu: list }]
  })
}

function applyVariant(sheetId: string, chart: ChartDef, v: ReturnType<typeof plainVariant>): void {
  const { wb } = doc()
  // Series that are laid out differently are rebuilt from the whole block (on the host when it runs), never a hydrated sample.
  void after(retype(wb, sheetId, chart, v), (patch) => { if (doc().wb === wb) objects.updateChart(wb, sheetId, chart.id, patch, { label: 'Change chart type' }) })
}

export function changeSelectedChartType(type: ChartType, stacked?: ChartDef['stacked']): void {
  withChart((sheetId, chart) => applyVariant(sheetId, chart, plainVariant(type, stacked)))
}

/** Right-click menu for a chart / picture. */
export function objectMenu(sheetId: string, id: string, kind: 'chart' | 'image'): MenuItem[] {
  const { wb } = doc()
  const ord = (label: string, action: objectTypes.ZOrderAction): MenuItem => ({ label, action: () => objects.reorderObject(wb, sheetId, id, action) })
  const onSheet = !wb.getSheet(sheetId)?.props.chartSheet
  const items: MenuItem[] = !onSheet ? [] : [
    { label: 'Cut', shortcut: 'Mod+X', action: () => copyObject(sheetId, id, true) },
    { label: 'Copy', shortcut: 'Mod+C', action: () => copyObject(sheetId, id, false) },
    { label: 'Duplicate', shortcut: 'Mod+D', action: () => duplicate(sheetId, id) },
    { label: 'Delete', shortcut: 'Delete', action: () => objects.deleteObjects(wb, sheetId, [id]) },
    { separator: true },
    { label: 'Bring to Front', action: () => objects.reorderObject(wb, sheetId, id, 'front'), submenu: undefined },
    ord('Bring Forward', 'forward'),
    ord('Send Backward', 'backward'),
    ord('Send to Back', 'back')
  ]
  if (kind === 'chart') {
    const chart = wb.getSheet(sheetId)?.props.charts.find((c) => c.id === id)
    if (chart) {
      const cur = currentChart(), el = cur?.chart.id === id ? cur.element : 'area', shown = shownChart(id), e = parseElement(el)
      const name = el === 'area' ? 'Chart Area' : elementName(chart, el, shown?.data)
      const series = ['series', 'point', 'labels', 'label', 'trend', 'error'].includes(e.kind) ? e.series : undefined
      const more: MenuItem[] = [
        ...(el !== 'area' ? [{ label: `Delete ${name}`, command: 'chart.deleteElement' }, { label: 'Reset to Match Style', command: 'chart.reset' }] : []),
        ...(el === 'title' || e.kind === 'axisTitle' ? [{ label: 'Edit Text', action: () => useCharts.setState({ typing: el }) }] : []),
        { label: series === undefined ? 'Add Chart Element' : 'Add to Series', submenu: elementGroups(chart, shown, series, editChart, openFormat).filter((g) => series === undefined || ['labels', 'error', 'trend'].includes(g.id)).map((g) => ({ label: g.label, submenu: g.items })) },
        { label: 'Change Chart Type…', action: () => openChartDialog(sheetId, id, 'type') },
        { label: 'Select Data…', action: () => openChartDialog(sheetId, id, 'data') },
        { separator: true },
        { label: 'Move Chart…', command: 'chart.move' },
        { label: 'Copy as Picture', command: 'chart.copyPicture' },
        { label: 'Save as Picture…', command: 'chart.savePicture' },
        { label: 'Save as Template…', command: 'chart.saveTemplate' },
        { separator: true },
        { label: `Format ${name}…`, shortcut: 'Mod+1', action: () => openFormat(el) }
      ]
      // An element of the chart was clicked: what can be done with it comes first.
      if (el !== 'area') items.unshift(...more, { separator: true })
      else items.push(...(items.length ? [{ separator: true } as MenuItem] : []), ...more)
    }
  } else {
    items.push({ separator: true }, { label: 'Reset Picture Size', action: () => void resetPictureSize(sheetId, id) })
  }
  return items
}

function offsetAnchor(sheetId: string, id: string, dx: number, dy: number) {
  const { wb } = doc()
  const found = objects.findObject(wb, sheetId, id)
  const g = geometry()
  if (!found || !g) return null
  const r = anchorRect(found.obj.anchor, g.cols, g.rows, g.zoom)
  return rectToAnchor({ ...r, x: Math.max(0, r.x + dx), y: Math.max(0, r.y + dy) }, g.cols, g.rows, g.zoom)
}

function duplicate(sheetId: string, id: string): void {
  const src = objects.findObject(doc().wb, sheetId, id)
  if (!src) return
  const anchor = shiftedAnchor(src.obj.anchor, 16, 16)
  // A copy with an id chosen here (duplicateObject's own id would only be known on the host).
  const copy = JSON.parse(JSON.stringify(src.obj)) as ChartDef | ImageDef
  copy.anchor = anchor
  delete copy.z
  const nid = newId(src.kind)
  if (src.kind === 'chart') objects.addChart(doc().wb, sheetId, { ...(copy as ChartDef), id: nid }, { label: 'Duplicate chart' })
  else objects.addImage(doc().wb, sheetId, { ...(copy as ImageDef), id: nid }, { label: 'Duplicate picture' })
  useObjects.getState().select({ sheetId, id: nid, kind: src.kind })
}

/** Anchor moved by (dx, dy) screen px (falls back to whole cells when no grid is mounted). */
function shiftedAnchor(anchor: ChartDef['anchor'], dx: number, dy: number): ChartDef['anchor'] {
  const g = geometry()
  if (g) {
    const r = anchorRect(anchor, g.cols, g.rows, g.zoom)
    return rectToAnchor({ ...r, x: Math.max(0, r.x + dx), y: Math.max(0, r.y + dy) }, g.cols, g.rows, g.zoom)
  }
  const dr = Math.sign(dy)
  const dc = Math.sign(dx)
  return { from: { ...anchor.from, row: anchor.from.row + dr, col: anchor.from.col + dc }, to: { ...anchor.to, row: anchor.to.row + dr, col: anchor.to.col + dc } }
}

/** Same size, top-left at a cell. */
function anchorAtCell(anchor: ChartDef['anchor'], row: number, col: number): ChartDef['anchor'] {
  const g = geometry()
  if (g) {
    const r = anchorRect(anchor, g.cols, g.rows, g.zoom)
    return rectToAnchor({ ...r, x: g.cols.offset(col), y: g.rows.offset(row) }, g.cols, g.rows, g.zoom)
  }
  const dr = row - anchor.from.row
  const dc = col - anchor.from.col
  return { from: { ...anchor.from, row, col, dx: 0, dy: 0 }, to: { ...anchor.to, row: anchor.to.row + dr, col: anchor.to.col + dc } }
}

/** Copy (or cut) an object into the object clipboard. Supersedes copied cells. */
export function copyObject(sheetId: string, id: string, cut: boolean): boolean {
  const { wb } = doc()
  const found = objects.findObject(wb, sheetId, id)
  if (!found) return false
  const marker = '\u2063Cellar ' + (found.kind === 'chart' ? 'chart ' : 'picture ') + Math.random().toString(36).slice(2, 10)
  useObjects.setState({ clipboard: { kind: found.kind, obj: JSON.parse(JSON.stringify(found.obj)), sheetId, cut, pastes: 0, marker } })
  if (useUi.getState().clip) useUi.getState().set({ clip: null })
  // Put a marker on the system clipboard: if it changes, something newer was copied elsewhere.
  void globalThis.navigator?.clipboard?.writeText?.(marker).catch(() => {})
  if (cut) objects.deleteObjects(wb, sheetId, [id], { label: 'Cut' })
  return true
}

/** Paste the object clipboard onto the active sheet. Works with nothing selected (after a cut). */
export function pasteObject(): boolean {
  const clip = useObjects.getState().clipboard
  if (!clip) return false
  const { wb, sheetId, sel } = doc()
  const anchor = !clip.cut && clip.sheetId === sheetId ? shiftedAnchor(clip.obj.anchor, 16 * (clip.pastes + 1), 16 * (clip.pastes + 1)) : anchorAtCell(clip.obj.anchor, sel.active.row, sel.active.col)
  const copy = JSON.parse(JSON.stringify(clip.obj))
  const id = newId(clip.kind)
  if (clip.kind === 'chart') objects.addChart(wb, sheetId, { ...(copy as ChartDef), id, z: undefined, anchor }, { label: 'Paste' })
  else objects.addImage(wb, sheetId, { ...(copy as ImageDef), id, z: undefined, anchor }, { label: 'Paste' })
  useObjects.setState({ clipboard: { ...clip, pastes: clip.pastes + 1 } })
  useObjects.getState().select({ sheetId, id, kind: clip.kind })
  return true
}

/** Is the object clipboard still the most recent copy (system clipboard unchanged)? */
async function objectClipboardCurrent(): Promise<boolean> {
  const clip = useObjects.getState().clipboard
  if (!clip) return false
  const cb = globalThis.navigator?.clipboard
  if (!cb?.readText) return true
  try {
    const text = await cb.readText()
    if (text === clip.marker) return true
    useObjects.setState({ clipboard: null })
    return false
  } catch {
    return true
  }
}

async function resetPictureSize(sheetId: string, id: string): Promise<void> {
  const { wb } = doc()
  const found = objects.findObject(wb, sheetId, id)
  if (!found || found.kind !== 'image') return
  const img = await loadImage((found.obj as ImageDef).src)
  const a = found.obj.anchor.from
  objects.setObjectAnchors(wb, sheetId, new Map([[id, anchorFor(a.row, a.col, img.naturalWidth, img.naturalHeight)]]), { label: 'Reset picture size' })
}

/** Keyboard on a selected object (React or native event). Returns true when handled. */
export function objectKeyDown(e: Pick<KeyboardEvent, 'key' | 'shiftKey' | 'ctrlKey' | 'metaKey' | 'altKey' | 'preventDefault' | 'stopPropagation'>, sheetId: string, id: string, kind: 'chart' | 'image'): boolean {
  const { wb } = doc()
  const mod = modKey(e)
  const stop = () => {
    e.preventDefault()
    e.stopPropagation()
  }
  const cur = kind === 'chart' ? currentChart() : null, inside = !!cur && cur.element !== 'area'
  const chartSheet = !!wb.getSheet(sheetId)?.props.chartSheet
  if (e.key === 'Delete' || e.key === 'Backspace') {
    stop()
    if (inside) { deleteSelectedElement(); return true }
    if (chartSheet) return true
    objects.deleteObjects(wb, sheetId, [id])
    focusGrid()
    return false
  }
  if (e.key === 'Escape') {
    stop()
    if (inside) { selectElement('area'); return true }
    if (chartSheet) return true
    useObjects.getState().select(null)
    focusGrid()
    return false
  }
  if (e.key.startsWith('Arrow')) {
    stop()
    if (cur && (inside || chartSheet)) { if (!inside) selectElement('plot'); else stepElement(e.key as 'ArrowUp'); return true }
    const step = mod ? 1 : 8
    const d = { ArrowUp: [0, -step], ArrowDown: [0, step], ArrowLeft: [-step, 0], ArrowRight: [step, 0] }[e.key] ?? [0, 0]
    const anchor = offsetAnchor(sheetId, id, d[0], d[1])
    if (anchor) objects.setObjectAnchors(wb, sheetId, new Map([[id, anchor]]), { label: 'Move object' })
    return true
  }
  const k = e.key.toLowerCase()
  if (cur && mod && !e.altKey && !e.shiftKey && k === '1') {
    stop()
    openFormat()
    return true
  }
  if (chartSheet && (e.key === 'Tab' || (mod && !e.altKey && (k === 'd' || k === 'x' || k === 'v')))) {
    stop()
    return true
  }
  if (mod && !e.altKey && k === 'd') {
    stop()
    duplicate(sheetId, id)
    return true
  }
  if (mod && !e.altKey && k === 'c') {
    stop()
    copyObject(sheetId, id, false)
    return true
  }
  if (mod && !e.altKey && k === 'x') {
    stop()
    copyObject(sheetId, id, true)
    focusGrid()
    return false
  }
  if (mod && !e.altKey && k === 'v' && useObjects.getState().clipboard) {
    stop()
    pasteObject()
    return true
  }
  if (e.key === 'Enter' && kind === 'chart') {
    stop()
    const el = cur?.element ?? 'area'
    if (el === 'title' || parseElement(el).kind === 'axisTitle') useCharts.setState({ typing: el })
    else openFormat()
    return false
  }
  if (e.key === 'Tab') {
    // Cycle through the sheet's objects like Excel.
    stop()
    const all = objects.sheetObjects(wb, sheetId)
    const i = all.findIndex((o) => o.obj.id === id)
    const next = all[(i + (e.shiftKey ? all.length - 1 : 1)) % all.length]
    if (next) useObjects.getState().select({ sheetId, id: next.obj.id, kind: next.kind })
    return true
  }
  return false
}

// ---------------------------------------------------------------------------
// sparklines
// ---------------------------------------------------------------------------

export function selectedSparklineGroups(): SparklineGroup[] {
  const { sheet, sel } = doc()
  return groupsInRanges(sheet, sel.ranges)
}

function sparkPatch(patch: Partial<SparklineGroup>, label: string): void {
  const groups = selectedSparklineGroups()
  if (!groups.length) return
  const { wb, sheetId } = doc()
  updateSparklineGroups(wb, sheetId, groups.map((g) => g.id), patch, { label })
}

// ---------------------------------------------------------------------------
// registration
// ---------------------------------------------------------------------------

export function registerObjectActions(): void {
  const hasChart = () => !!selectedChart()
  const hasObject = () => !!selectedObject()
  const hasSpark = () => selectedSparklineGroups().length > 0
  const sel = () => selectedObject()
  register([
    { id: 'insert.chart', label: 'Insert Chart…', run: () => openChartDialog(doc().sheetId, undefined) },
    {
      id: 'insert.chartType',
      label: 'Insert Chart',
      run: (arg) => {
        const a = (typeof arg === 'string' ? { type: arg } : arg ?? {}) as Pick<InsertChartOptions, 'type' | 'stacked' | 'variant' | 'template'>
        insertChart({ type: a.type, stacked: a.stacked, variant: a.variant, template: a.template })
      }
    },
    { id: 'insert.recommendedChart', label: 'Recommended Charts', run: () => void insertChart({}), shortcut: 'Alt+F1' },
    { id: 'insert.picture', label: 'Pictures', run: () => insertPicture() },
    { id: 'insert.sparkline', label: 'Sparklines', run: (arg) => useUi.getState().openDialog({ type: 'sparklines', sparkType: (arg as SparklineType) ?? 'line' } as never) },
    // chart design
    { id: 'chart.changeType', label: 'Change Chart Type', run: () => withChart((sid, c) => openChartDialog(sid, c.id, 'type')), enabled: hasChart },
    { id: 'chart.selectData', label: 'Select Data', run: () => withChart((sid, c) => openChartDialog(sid, c.id, 'data')), enabled: hasChart },
    {
      id: 'chart.switchRowCol',
      label: 'Switch Row/Column',
      enabled: () => !!selectedChart() && !selectedChart()!.chart.pivot,
      run: () =>
        withChart((sid, c) => {
          const text = chartRangeText(c)
          void after(text ? setChartData(sid, c, text, !seriesByColumns(c)) : 'This chart has no single data range.', (err) => { if (err) msg(err) })
        })
    },
    { id: 'chart.title', label: 'Chart Title', enabled: hasChart, run: (arg) => updateSelectedChart({ title: arg === 'none' ? '' : typeof arg === 'string' && arg !== 'above' ? arg : undefined }, 'Chart title') },
    { id: 'chart.legend', label: 'Legend', enabled: hasChart, run: (arg) => updateSelectedChart({ legend: (arg as ChartDef['legend']) ?? 'bottom' }, 'Legend') },
    { id: 'chart.dataLabels', label: 'Data Labels', enabled: hasChart, run: () => withChart((_s, c) => updateSelectedChart({ dataLabels: !c.dataLabels }, 'Data labels')) },
    { id: 'chart.gridlines', label: 'Gridlines', enabled: hasChart, run: () => withChart((_s, c) => updateSelectedChart({ gridlines: c.gridlines === false }, 'Gridlines')) },
    {
      id: 'chart.axisTitles',
      label: 'Axis Titles',
      enabled: hasChart,
      run: () => withChart((_s, c) => updateSelectedChart(c.xAxisTitle || c.yAxisTitle ? { xAxisTitle: undefined, yAxisTitle: undefined } : { xAxisTitle: 'Axis Title', yAxisTitle: 'Axis Title' }, 'Axis titles'))
    },
    { id: 'chart.palette', label: 'Change Colors', enabled: hasChart, run: (arg) => withChart((_s, c) => updateSelectedChart({ palette: String(arg), series: c.series.map((s) => ({ ...s, color: undefined })) }, 'Change colors')) },
    { id: 'chart.type', label: 'Chart Type', enabled: hasChart, run: (arg) => { const a = arg as { type: ChartType; stacked?: ChartDef['stacked'] }; changeSelectedChartType(a.type, a.stacked) } },
    // objects
    { id: 'object.delete', label: 'Delete', enabled: () => hasObject() && !doc().sheet.props.chartSheet, run: () => { const s = sel(); if (s) objects.deleteObjects(doc().wb, s.sheetId, [s.id]); focusGrid() } },
    { id: 'object.duplicate', label: 'Duplicate', enabled: () => hasObject() && !doc().sheet.props.chartSheet, run: () => { const s = sel(); if (s) duplicate(s.sheetId, s.id) } },
    { id: 'object.order', label: 'Arrange', enabled: hasObject, run: (arg) => { const s = sel(); if (s) objects.reorderObject(doc().wb, s.sheetId, s.id, arg as objectTypes.ZOrderAction) } },
    { id: 'picture.resetSize', label: 'Reset Picture Size', enabled: () => sel()?.kind === 'image', run: () => { const s = sel(); if (s) void resetPictureSize(s.sheetId, s.id) } },
    // sparklines
    { id: 'sparkline.type', label: 'Sparkline Type', enabled: hasSpark, run: (arg) => sparkPatch({ type: arg as SparklineType }, 'Change sparkline type') },
    { id: 'sparkline.toggle', label: 'Show Points', enabled: hasSpark, run: (arg) => { const key = arg as 'highPoint' | 'lowPoint' | 'firstPoint' | 'lastPoint' | 'negativePoints' | 'markers' | 'showAxis'; const g = selectedSparklineGroups()[0]; if (g) sparkPatch({ [key]: !g[key] }, 'Sparkline points') } },
    { id: 'sparkline.color', label: 'Sparkline Color', enabled: hasSpark, run: (arg) => sparkPatch({ color: (arg as string) || '#376092' }, 'Sparkline color') },
    { id: 'sparkline.markerColor', label: 'Marker Color', enabled: hasSpark, run: (arg) => sparkPatch({ markerColor: (arg as string) || '#D00000', highColor: (arg as string) || '#D00000', lowColor: (arg as string) || '#D00000', firstColor: (arg as string) || '#D00000', lastColor: (arg as string) || '#D00000', negativeColor: (arg as string) || '#D00000' }, 'Marker color') },
    { id: 'sparkline.axis', label: 'Axis', enabled: hasSpark, run: (arg) => sparkPatch(arg === 'group' ? { minAxis: 'group', maxAxis: 'group' } : { minAxis: 'individual', maxAxis: 'individual' }, 'Sparkline axis') },
    { id: 'sparkline.clear', label: 'Clear Sparklines', enabled: hasSpark, run: (arg) => { const { wb, sheetId, sel: s } = doc(); wb.transact('Clear sparklines', () => { for (const r of s.ranges) clearSparklines(wb, sheetId, r, arg === 'group') }) } }
  ])
  registerChartActions()
  // Shared edit commands (keyboard, ribbon, context menus, native menu incl. macOS menu-consumed
  // shortcuts) act on the selected object / object clipboard first, then fall back to cells.
  const wrap = (id: string, handle: (arg: unknown) => boolean | Promise<boolean>, active: () => boolean) => {
    const base = getCommand(id)
    if (!base || (base as CommandDef & { objectAware?: boolean }).objectAware) return
    const def: CommandDef & { objectAware: boolean } = {
      ...base,
      objectAware: true,
      enabled: () => (!useUi.getState().editing && active()) || (base.enabled ? base.enabled() : true),
      run: async (arg) => {
        if (!useUi.getState().editing && active() && (await handle(arg))) return
        await base.run(arg)
      }
    }
    register([def])
  }
  const sel1 = () => selectedObject()
  wrap('edit.copy', () => { const o = sel1(); return !!o && copyObject(o.sheetId, o.id, false) }, () => !!sel1())
  wrap('edit.cut', () => { const o = sel1(); if (!o) return false; const ok = copyObject(o.sheetId, o.id, true); focusGrid(); return ok }, () => !!sel1())
  wrap('edit.paste', async () => (await objectClipboardCurrent()) && pasteObject(), () => !!useObjects.getState().clipboard)
  wrap('edit.delete', () => { const o = sel1(); if (!o) return false; if (deleteSelectedElement()) return true; objects.deleteObjects(doc().wb, o.sheetId, [o.id]); focusGrid(); return true }, () => !!sel1())
  wrap('edit.fillDown', () => { const o = sel1(); if (!o) return false; duplicate(o.sheetId, o.id); return true }, () => !!sel1())
}
