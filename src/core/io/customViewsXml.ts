/**
 * Custom views in the file: <customWorkbookViews> lists them, every sheet has its part in
 * <customSheetViews>, and hidden names (Z_<GUID>_.wvu.Rows, .Cols, .PrintArea, .PrintTitles,
 * .FilterData) hold the ranges.
 */
import { colToLetters, formatAddress, parseAddress, quoteSheetName, MAX_COLS, MAX_ROWS, type RangeAddress } from '../model/address'
import type { AutoFilter, CustomSheetView, CustomView, DefinedName } from '../model/types'
import type { Workbook } from '../model/workbook'
import { elements, escapeXml, unescapeXml } from './ooxml'
import { pageXml, parseAreaRef, printFromSheet, spliceBreaks, spliceHeaderFooterFlags, splitRefs } from './printXml'
import { autoFilterFrom, autoFilterXml, type AddDxf, type DxfColors } from './tableXml'
import { sliceKids } from './preserve/xml'
import { viewModeFrom } from './viewXml'

const NAME = /^Z_([0-9A-F]{8}(?:_[0-9A-F]{4}){3}_[0-9A-F]{12})_\.wvu\.(FilterData|PrintArea|PrintTitles|Rows|Cols)$/i
const on = (v: string | undefined) => v === '1' || v === 'true'
const off = (v: string | undefined) => v === '0' || v === 'false'
const guid = (v: string | undefined) => /^\{?([0-9A-F]{8}(?:-[0-9A-F]{4}){3}-[0-9A-F]{12})\}?$/i.exec(v ?? '')?.[1].toUpperCase()
const isRows = (r: RangeAddress) => r.start.col === 0 && r.end.col === MAX_COLS - 1
const isCols = (r: RangeAddress) => r.start.row === 0 && r.end.row === MAX_ROWS - 1

/** Views by GUID, before the names are read. */
export interface CustomViewsInFile { views: CustomView[]; sheetIds: string[] }

export function customViewsFrom(workbookXml: string): CustomViewsInFile | null {
  const views = elements(workbookXml, 'customWorkbookView').flatMap((e): (CustomView & { tab: string })[] => {
    const id = guid(e.attrs.guid), name = unescapeXml(e.attrs.name ?? '')
    return id && name ? [{ id, name, print: !off(e.attrs.includePrintSettings), hidden: !off(e.attrs.includeHiddenRowCol), tab: e.attrs.activeSheetId, sheets: {} }] : []
  })
  if (!views.length) return null
  return { views: views.map(({ tab: _t, ...v }) => v), sheetIds: views.map((v) => v.tab) }
}

const num = (v: string | undefined) => (v !== undefined && Number.isFinite(Number(v)) ? Number(v) : undefined)

/** A sheet's <customSheetViews>. */
export function customSheetViewsFrom(all: CustomViewsInFile, sheetId: string, sheetXml: string, dxfs: DxfColors): void {
  const block = elements(sheetXml, 'customSheetViews')[0]
  for (const e of block ? elements(block.body, 'customSheetView') : []) {
    const view = all.views.find((v) => v.id === guid(e.attrs.guid)), a = e.attrs
    if (!view) continue
    const pane = elements(e.body, 'pane')[0]?.attrs, x = Math.round(num(pane?.xSplit) ?? 0), y = Math.round(num(pane?.ySplit) ?? 0)
    const margins = elements(e.body, 'pageMargins')[0]?.attrs, filter = autoFilterFrom(e.body, dxfs)
    const active = parseAddress(elements(e.body, 'selection').at(-1)?.attrs.activeCell ?? ''), topLeft = parseAddress(a.topLeftCell ?? ''), to = parseAddress(pane?.topLeftCell ?? '')
    const print = view.print ? printFromSheet({ fitToPage: on(a.fitToPage), margins }, {}, e.body) ?? {} : undefined
    view.sheets[sheetId] = {
      zoom: (num(a.scale) ?? 100) / 100, ...(viewModeFrom(a.view) ? { view: viewModeFrom(a.view) } : {}),
      ...(off(a.showGridLines) ? { showGridlines: false } : {}), ...(off(a.showRowCol) ? { showHeaders: false } : {}), ...(on(a.showFormulas) ? { showFormulas: true } : {}),
      ...(a.state && a.state !== 'visible' ? { hidden: true } : {}),
      ...(topLeft ? { topLeft: { row: topLeft.row, col: topLeft.col } } : {}), ...(active ? { active: { row: active.row, col: active.col } } : {}),
      ...(x || y ? (/^frozen/.test(pane?.state ?? '') ? { freeze: { rows: y, cols: x } } : { split: { rows: y, cols: x, ...(to ? { to: { row: to.row, col: to.col } } : {}) } }) : {}),
      ...(print ? { print } : {}), ...(filter ? { filter } : {})
    }
  }
}

/** Takes the names that belong to views out of the workbook's; those that cannot be read stay names. */
export function customViewNames(all: CustomViewsInFile, names: DefinedName[]): DefinedName[] {
  return names.filter((n) => {
    const m = NAME.exec(n.name), view = m && all.views.find((v) => v.id === m[1].replace(/_/g, '-').toUpperCase()), s = view && n.scopeSheetId ? view.sheets[n.scopeSheetId] : undefined
    if (!m || !s) return true
    const areas = splitRefs(n.formula).map((r) => (r.includes('#') ? null : parseAreaRef(r))), kind = m[2].toLowerCase()
    if (!areas.length || !areas.every((r): r is RangeAddress => !!r)) return true
    if (kind === 'rows' && areas.every(isRows)) s.hiddenRows = areas.map((r) => [r.start.row, r.end.row])
    else if (kind === 'cols' && areas.every(isCols)) s.hiddenCols = areas.map((r) => [r.start.col, r.end.col])
    else if (kind === 'filterdata' && s.filter && areas.length === 1 && JSON.stringify(s.filter.range) === JSON.stringify(areas[0])) return false
    else if (kind === 'printarea' && s.print) { s.print.printArea = areas[0]; if (areas.length > 1) s.print.extraPrintAreas = areas.slice(1) }
    else if (kind === 'printtitles' && s.print && areas.every((r) => isRows(r) || isCols(r))) {
      for (const r of areas) if (isRows(r)) s.print.printTitlesRows = [r.start.row, r.end.row]; else s.print.printTitlesCols = [r.start.col, r.end.col]
    } else return true
    return false
  })
}

// ---- writing ------------------------------------------------------------------

/** What a view must say to be the one that was read (preserve keeps the file's own text of those). */
export const customViewKey = (v: CustomView, sheetId: string): string => JSON.stringify([v.print, v.hidden, v.sheets[sheetId] ?? null])

const lines = (rows: boolean, [a, b]: [number, number]) => (rows ? `$${a + 1}:$${b + 1}` : `$${colToLetters(a)}:$${colToLetters(b)}`)
const area = (r: RangeAddress) => (isRows(r) ? lines(true, [r.start.row, r.end.row]) : isCols(r) ? lines(false, [r.start.col, r.end.col]) : `$${colToLetters(r.start.col)}$${r.start.row + 1}:$${colToLetters(r.end.col)}$${r.end.row + 1}`)

/** <definedName> elements of all views. */
export function customViewNamesXml(wb: Workbook): string {
  const taken = new Set(wb.names.filter((n) => NAME.test(n.name)).map((n) => `${n.scopeSheetId}|${n.name.toLowerCase()}`))
  return (wb.props.customViews ?? []).flatMap((v) => wb.sheets.flatMap((s, i) => {
    const x = v.sheets[s.id], p = x?.print
    if (!x) return []
    const name = (kind: string, refs: string[]) => {
      const full = `Z_${v.id.replace(/-/g, '_')}_.wvu.${kind}`
      return refs.length && !taken.has(`${s.id}|${full.toLowerCase()}`) ? [`<definedName name="${full}" localSheetId="${i}" hidden="1">${escapeXml(refs.map((r) => `${quoteSheetName(s.name)}!${r}`).join(','))}</definedName>`] : []
    }
    return [
      ...name('Cols', (x.hiddenCols ?? []).map((l) => lines(false, l))), ...name('FilterData', x.filter ? [area(x.filter.range)] : []),
      ...name('PrintArea', p?.printArea ? [p.printArea, ...(p.extraPrintAreas ?? [])].map(area) : []),
      ...name('PrintTitles', [...(p?.printTitlesCols ? [lines(false, p.printTitlesCols)] : []), ...(p?.printTitlesRows ? [lines(true, p.printTitlesRows)] : [])]),
      ...name('Rows', (x.hiddenRows ?? []).map((l) => lines(true, l)))
    ]
  })).join('')
}

export const customWorkbookViewXml = (v: CustomView, activeSheetId: number): string =>
  `<customWorkbookView name="${escapeXml(v.name)}" guid="{${v.id}}"${v.print ? '' : ' includePrintSettings="0"'}${v.hidden ? '' : ' includeHiddenRowCol="0"'} windowWidth="1440" windowHeight="765" activeSheetId="${activeSheetId}"/>`

const PAGE_ORDER = ['rowBreaks', 'colBreaks', 'pageMargins', 'printOptions', 'pageSetup', 'headerFooter']
/** A sheet's part of a view. */
export function customSheetViewXml(v: CustomView, x: CustomSheetView, dxf: AddDxf): string {
  const q = x.print, f: AutoFilter | undefined = x.filter
  const { rows, cols } = x.freeze ?? x.split ?? { rows: 0, cols: 0 }, pane = rows && cols ? 'bottomRight' : rows ? 'bottomLeft' : 'topRight'
  const first = x.freeze ? { row: rows, col: cols } : x.split?.to ?? { row: rows, col: cols }
  const page = q ? sliceKids(spliceBreaks(spliceHeaderFooterFlags(`<worksheet>${pageXml(q)}</worksheet>`, q), q)).kids.filter((k) => PAGE_ORDER.includes(k.tag)).sort((a, b) => PAGE_ORDER.indexOf(a.tag) - PAGE_ORDER.indexOf(b.tag)).map((k) => k.xml).join('') : ''
  const attrs = (x.zoom !== 1 ? ` scale="${Math.round(x.zoom * 100)}"` : '') + (x.showGridlines === false ? ' showGridLines="0"' : '') + (x.showHeaders === false ? ' showRowCol="0"' : '') + (x.showFormulas ? ' showFormulas="1"' : '') +
    (q && (q.fitToWidth !== undefined || q.fitToHeight !== undefined) ? ' fitToPage="1"' : '') + (q?.printArea ? ' printArea="1"' : '') + (f && Object.keys(f.columns).length ? ' filter="1"' : '') + (f ? ' showAutoFilter="1"' : '') +
    (x.view ? ` view="${x.view}"` : '') + (x.hiddenRows ? ' hiddenRows="1"' : '') + (x.hiddenCols ? ' hiddenColumns="1"' : '') + (x.hidden ? ' state="hidden"' : '') + (x.topLeft && !x.freeze ? ` topLeftCell="${formatAddress(x.topLeft)}"` : '')
  const cell = x.active ? formatAddress(x.active) : undefined
  return `<customSheetView guid="{${v.id}}"${attrs}>` +
    (rows || cols ? `<pane${cols ? ` xSplit="${cols}"` : ''}${rows ? ` ySplit="${rows}"` : ''} topLeftCell="${formatAddress(first)}" activePane="${pane}"${x.freeze ? ' state="frozen"' : ''}/>` : '') +
    (cell ? `<selection${rows || cols ? ` pane="${pane}"` : ''} activeCell="${cell}" sqref="${cell}"/>` : '') +
    page + (f ? autoFilterXml(f, dxf) : '') + '</customSheetView>'
}
