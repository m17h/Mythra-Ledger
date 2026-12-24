/**
 * How the windows of a file show it: <sheetView> in every sheet (one per window), <workbookView> in the
 * workbook. Every view has its own zoom. Sizes are in twentieths of a point (15 to the pixel), those of split panes with the headings.
 */
import { formatAddress, formatRange, parseAddress, parseRange, type CellAddress } from '../model/address'
import type { BookWindow, FreezePanes, SheetPlace, SheetProps, SheetViewMode, SplitPanes } from '../model/types'
import type { Workbook } from '../model/workbook'
import type { Sheet } from '../model/sheet'
import { sheetView, type SheetViewProps } from '../commands/view'
import { attr, clone, elementsOf, kid, kidsNamed, local, parseEl, serialize, setAttr, type El } from './preserve/xml'

export const viewModeFrom = (v: string | undefined): SheetViewMode | undefined => (v === 'pageBreakPreview' || v === 'pageLayout' ? v : undefined)
const ZOOMS = { normal: 'zoomScaleNormal', pageBreakPreview: 'zoomScaleSheetLayoutView', pageLayout: 'zoomScalePageLayoutView' } as const

/** Attributes of <sheetView>: the view, and the zoom of those not shown (`zoomScale` is that of the one shown). */
export function viewFromFile(a: Record<string, string | undefined>): Pick<SheetProps, 'view' | 'viewZooms'> {
  const view = viewModeFrom(a.view), zooms: NonNullable<SheetProps['viewZooms']> = {}
  for (const k of Object.keys(ZOOMS) as (keyof typeof ZOOMS)[]) {
    const n = Number(a[ZOOMS[k]] ?? 0)
    // 0 means "not chosen yet".
    if (k !== (view ?? 'normal') && n >= 10 && n <= 400) zooms[k] = n / 100
  }
  return { ...(view ? { view } : {}), ...(Object.keys(zooms).length ? { viewZooms: zooms } : {}) }
}
type Shown = Partial<Pick<SheetProps, 'view' | 'viewZooms' | 'zoom'>>
/** The other way round. Nothing for a sheet that was only ever shown in Normal view. */
function viewList(p: Shown): Record<string, string> {
  if (!p.view && !p.viewZooms) return {}
  const zooms = { ...p.viewZooms, [p.view ?? 'normal']: p.zoom ?? 1 }
  return { ...(p.view ? { view: p.view } : {}), ...Object.fromEntries((Object.keys(ZOOMS) as (keyof typeof ZOOMS)[]).flatMap((k) => (zooms[k] === undefined ? [] : [[ZOOMS[k], String(Math.round(zooms[k] * 100))]]))) }
}
export const viewAttrs = (p: Shown): string => Object.entries(viewList(p)).map(([k, v]) => ` ${k}="${v}"`).join('')
/** The same in XML of ExcelJS, which knows only a part of them. */
export function spliceView(xml: string, p: Shown): string {
  const attrs = viewAttrs(p)
  return attrs ? xml.replace(/<sheetView\b([^>]*?)(\/?)>/, (_m, a: string, close: string) => `<sheetView${a.replace(/\s+(view|zoomScaleNormal|zoomScaleSheetLayoutView|zoomScalePageLayoutView)="[^"]*"/g, '')}${attrs}${close}>`) : xml
}

/* Split panes: sizes in twentieths of a point (15 to the pixel), headings included. */
const TWIPS = 15

export function splitFromFile(x: number | undefined, y: number | undefined, topLeft: string | undefined): SplitPanes | undefined {
  const size = (v: number | undefined) => (v !== undefined && v > 0 ? Math.round(v / TWIPS) : undefined)
  const w = size(x), h = size(y), to = topLeft ? parseAddress(topLeft) : null
  if (!w && !h) return undefined
  return { ...(w ? { x: w } : {}), ...(h ? { y: h } : {}), ...(to ? { to: { row: to.row, col: to.col } } : {}) }
}

export function splitForFile(s: SplitPanes): { xSplit?: number; ySplit?: number; topLeftCell: string } {
  const size = (v: number | undefined) => (v ? Math.round(v * TWIPS) : undefined)
  return { xSplit: size(s.x), ySplit: size(s.y), topLeftCell: formatAddress(s.to ?? { row: 0, col: 0 }) }
}

const on = (v: string | undefined, absent: boolean): boolean => (v === undefined ? absent : /^(1|true)$/.test(v))
const cell = (a: CellAddress | null | undefined): CellAddress | undefined => (a ? { row: a.row, col: a.col } : undefined)
const same = (a: unknown, b: unknown): boolean => JSON.stringify(a) === JSON.stringify(b)
const PANES = { topLeft: 'tl', topRight: 'tr', bottomLeft: 'bl', bottomRight: 'br' } as const
const PANE_NAME = { tl: 'topLeft', tr: 'topRight', bl: 'bottomLeft', br: 'bottomRight' } as const
type Pane = keyof typeof PANE_NAME
/** The pane that has the keys when nothing else is said: the last one. */
const lastPane = (rows: unknown, cols: unknown): Pane => (rows && cols ? 'br' : rows ? 'bl' : cols ? 'tr' : 'tl')
/** Excel gives up on lists of areas that are longer. */
const MAX_AREAS = 8192

const idOf = (v: El): number => Number(attr(v, 'workbookViewId') ?? 0)
const viewOf = (v: El): Partial<SheetViewProps> => {
  const a = v.attrs, pane = kid(v, 'pane'), n = (k: string) => Number(pane?.attrs[k] ?? 0) || 0
  const frozen = /^frozen/.test(pane?.attrs.state ?? '') && (n('xSplit') || n('ySplit')) ? { rows: n('ySplit'), cols: n('xSplit') } : undefined
  return {
    ...viewFromFile(a), zoom: (Number(a.zoomScale) || 100) / 100, showGridlines: on(a.showGridLines, true), showHeaders: on(a.showRowColHeaders, true),
    hideOutline: on(a.showOutlineSymbols, true) ? undefined : true, freeze: frozen, split: frozen || !pane ? undefined : splitFromFile(n('xSplit'), n('ySplit'), attr(pane, 'topLeftCell'))
  }
}

/** Only what is not as it would be anyway; what does not fit the panes goes. */
function tidy(p: SheetPlace, freeze: FreezePanes | undefined, split: SplitPanes | undefined): SheetPlace {
  const out: SheetPlace = {}, corner = freeze || split ? cell(p.corner) : undefined, top = freeze ? undefined : cell(p.top), active = cell(p.active)
  if (p.view) out.view = p.view
  if (top && (top.row || top.col)) out.top = top
  const start = freeze ? { row: freeze.rows, col: freeze.cols } : split?.to ?? { row: 0, col: 0 }
  if (corner && !same(corner, cell(start)) && (!freeze || (corner.row >= freeze.rows && corner.col >= freeze.cols))) out.corner = corner
  if (split && p.pane && p.pane !== lastPane(split.y, split.x)) out.pane = p.pane
  const at = active && formatAddress(active), ranges = p.ranges?.length && !(p.ranges.length === 1 && formatRange(p.ranges[0]) === at) ? p.ranges.slice(0, MAX_AREAS).map((r) => ({ start: cell(r.start)!, end: cell(r.end)! })) : undefined
  if (active && (ranges || active.row || active.col)) out.active = active
  if (ranges) out.ranges = ranges
  return out
}

function placeOf(v: El, first: boolean): SheetPlace {
  const view = viewOf(v), pane = kid(v, 'pane'), active = PANES[(attr(pane, 'activePane') ?? 'topLeft') as keyof typeof PANES] ?? 'tl'
  const selections = kidsNamed(v, 'selection'), sel = selections.find((s) => (PANES[(attr(s, 'pane') ?? 'topLeft') as keyof typeof PANES] ?? 'tl') === active) ?? selections[0]
  const at = cell(parseAddress(attr(sel, 'activeCell') ?? 'A1')), ranges = (attr(sel, 'sqref') ?? '').split(/\s+/).filter(Boolean).map((r) => parseRange(r)).filter((r) => !!r)
  return tidy({
    ...(first ? {} : { view }), top: cell(parseAddress(attr(v, 'topLeftCell') ?? '')), corner: cell(parseAddress(attr(pane, 'topLeftCell') ?? '')),
    pane: active, active: at, ranges
  }, view.freeze, view.split)
}

/**
 * The windows of a file. `tabs`: the model's id of each tab, `views`: <sheetViews> of the sheets.
 * Undefined for the plain case: one window, at the top of the first sheet.
 */
export function windowsFromFile(bookViews: string | undefined, tabs: readonly (string | undefined)[], views: ReadonlyMap<string, string>, shownFirst: string | undefined): BookWindow[] | undefined {
  const all = bookViews ? elementsOf(parseEl(bookViews)) : []
  const windows: BookWindow[] = (all.length ? all : [undefined]).map((w) => {
    const [x, y, width, height] = ['xWindow', 'yWindow', 'windowWidth', 'windowHeight'].map((k) => Math.round(Number(attr(w, k) ?? NaN) / TWIPS))
    const sheet = tabs[Number(attr(w, 'activeTab') ?? 0)] ?? shownFirst
    return {
      ...(sheet ? { sheet } : {}), ...(all.length > 1 && width > 0 && height > 0 && Number.isFinite(x + y) ? { bounds: { x, y, width, height } } : {}),
      ...(/hidden/i.test(attr(w, 'visibility') ?? '') ? { hidden: true } : {}), sheets: {}
    }
  })
  for (const [id, xml] of views) {
    const seen = new Set<number>()
    for (const v of elementsOf(parseEl(xml))) {
      const n = idOf(v)
      if (!windows[n] || seen.has(n)) continue
      seen.add(n)
      const place = placeOf(v, !n)
      if (Object.keys(place).length) windows[n].sheets[id] = place
    }
  }
  return windows.length > 1 || windows[0].hidden || windows[0].sheet !== shownFirst || Object.keys(windows[0].sheets).length ? windows : undefined
}

/** The sheet window `i` shows: as it was left or as in the file, while that is there and visible. */
export function shownSheet(wb: Workbook, i: number, inFile?: string): string {
  const id = wb.props.windows?.[i]?.sheet ?? inFile, s = id === undefined ? undefined : wb.getSheet(id)
  return s && !s.props.hidden ? s.id : (wb.sheets.find((x) => !x.props.hidden) ?? wb.sheets[0]).id
}

/** Which windows show this sheet. */
export const shownIn = (wb: Workbook, sheetId: string): boolean[] => (wb.props.windows ?? [undefined]).map((_, i) => shownSheet(wb, i) === sheetId)

/** Bring <sheetViews> of a sheet up to date with the windows; a view that is right already stays as it is. */
export function putViews(el: El, sheet: Sheet, windows: readonly BookWindow[]): void {
  const first = elementsOf(el)[0]
  el.kids = windows.map((w, i) => {
    const had = elementsOf(el).find((v) => idOf(v) === i), v = had ?? { ...clone(first), kids: [] }, listed = w.sheets[sheet.id]
    setAttr(v, 'workbookViewId', i)
    // A sheet that came later is shown there as here.
    const view = i && listed?.view ? listed.view : i && had ? viewOf(had) : sheetView(sheet.props), { freeze, split } = view
    const want = tidy({ ...listed, view: undefined }, freeze, split)
    const { view: _, ...is } = had ? placeOf(had, false) : ({} as SheetPlace)
    if (had && same(is, want) && (!i || same(shape(viewOf(had)), shape(view)))) return v
    if (i) {
      setAttr(v, 'zoomScale', Math.round((view.zoom ?? 1) * 100))
      const own = viewList(view)
      for (const k of ['view', ...Object.values(ZOOMS)]) setAttr(v, k, own[k] ?? (had && k === ZOOMS.normal && Number(v.attrs[k]) ? v.attrs.zoomScale : undefined))
      for (const [k, value] of [['showGridLines', view.showGridlines !== false], ['showRowColHeaders', view.showHeaders !== false], ['showOutlineSymbols', !view.hideOutline]] as const) setAttr(v, k, value ? undefined : 0)
    }
    if (!freeze) setAttr(v, 'topLeftCell', want.top && formatAddress(want.top))
    const pane = paneEl(want, freeze, split), old = kid(v, 'pane'), at = want.active && formatAddress(want.active), key = pane && attr(pane, 'activePane')
    // Attributes in the order of the schema's examples: Excel does not care, people comparing files do.
    const attrs = { ...(key ? { pane: key } : {}), ...(at ? { activeCell: at } : {}) } as Record<string, string>
    const ranges = want.ranges, index = ranges && want.active ? ranges.findIndex((r) => inside(r, want.active!)) : 0
    if (index > 0) attrs.activeCellId = String(index)
    if (at || ranges) attrs.sqref = ranges ? (index < 0 ? [...ranges.map(formatRange), at].join(' ') : ranges.map(formatRange).join(' ')) : at!
    if (index < 0) attrs.activeCellId = String(ranges!.length)
    if (pane && old && old.attrs.state === pane.attrs.state && old.attrs.xSplit === pane.attrs.xSplit && old.attrs.ySplit === pane.attrs.ySplit) pane.attrs = { ...old.attrs, ...pane.attrs }
    v.kids = [...(pane ? [pane] : []), ...(Object.keys(attrs).length ? [{ name: 'selection', attrs, kids: [] }] : []), ...elementsOf(v).filter((k) => !['pane', 'selection', 'pivotSelection'].includes(local(k.name)))]
    return v
  })
}
const shape = (v: Partial<SheetViewProps>) => [viewList({ ...v, viewZooms: v.viewZooms ?? {} }), Math.round((v.zoom ?? 1) * 100), v.showGridlines !== false, v.showHeaders !== false, !!v.hideOutline, v.freeze?.rows ?? 0, v.freeze?.cols ?? 0, v.split?.x ?? 0, v.split?.y ?? 0, v.split?.to?.row, v.split?.to?.col]
const inside = (r: { start: CellAddress; end: CellAddress }, a: CellAddress) => a.row >= r.start.row && a.row <= r.end.row && a.col >= r.start.col && a.col <= r.end.col

function paneEl(p: SheetPlace, freeze: FreezePanes | undefined, split: SplitPanes | undefined): El | undefined {
  if (!freeze && !split) return undefined
  const { xSplit, ySplit, topLeftCell } = freeze ? { xSplit: freeze.cols || undefined, ySplit: freeze.rows || undefined, topLeftCell: formatAddress({ row: freeze.rows, col: freeze.cols }) } : splitForFile(split!)
  const el: El = { name: 'pane', attrs: {}, kids: [] }
  setAttr(el, 'xSplit', xSplit); setAttr(el, 'ySplit', ySplit)
  setAttr(el, 'topLeftCell', p.corner ? formatAddress(p.corner) : topLeftCell)
  setAttr(el, 'activePane', PANE_NAME[(split && p.pane) || lastPane(ySplit, xSplit)])
  if (freeze) setAttr(el, 'state', 'frozen')
  return el
}

/** Bring <bookViews> up to date with the windows. `tab`: the number of a sheet's tab. */
export function putBookViews(el: El, windows: readonly BookWindow[], tab: (window: number) => number): void {
  const had = elementsOf(el)
  el.kids = windows.map((w, i) => {
    const v = had[i] ?? { name: 'workbookView', attrs: {}, kids: [] }, now = /hidden/i.test(v.attrs.visibility ?? '')
    if (!!w.hidden !== now) setAttr(v, 'visibility', w.hidden ? 'hidden' : undefined)
    if (w.bounds) for (const [k, px] of [['xWindow', w.bounds.x], ['yWindow', w.bounds.y], ['windowWidth', w.bounds.width], ['windowHeight', w.bounds.height]] as const) if (Math.round(Number(v.attrs[k] ?? NaN) / TWIPS) !== px) setAttr(v, k, px * TWIPS)
    setAttr(v, 'activeTab', tab(i) || undefined)
    delete v.attrs.firstSheet
    return v
  })
}

/** Both, for a file written from nothing. */
export function windowViews(xml: string, wb: Workbook, sheet: Sheet): string {
  const el = parseEl(xml), selected = shownIn(wb, sheet.id)
  putViews(el, sheet, wb.props.windows!)
  elementsOf(el).forEach((v, i) => setAttr(v, 'tabSelected', selected[i] ? 1 : undefined))
  return serialize(el)
}
export function bookViewsXml(wb: Workbook): string {
  const el = parseEl('<bookViews><workbookView/></bookViews>')
  putBookViews(el, wb.props.windows ?? [{ sheets: {} }], (i) => wb.sheetIndex(shownSheet(wb, i)))
  return serialize(el)
}
