/** Shared pieces of reading and writing the parts of slicers and timelines. */
import type { SlicerCache, SlicerView } from '../../slicers/types'
import { SLICER_ROW, TIMELINE_LEVELS } from '../../slicers/types'
import { serialToIso } from '../pivot/xml'

const MS = 'http://schemas.microsoft.com/office'
export const X14 = `${MS}/spreadsheetml/2009/9/main`
export const X15 = `${MS}/spreadsheetml/2010/11/main`

/** Slicers of PivotTables, slicers of tables and timelines are listed apart, on the sheet and in the workbook. */
export type ListKind = 'pivot' | 'table' | 'timeline'
export const LISTS: Record<ListKind, { sheetExt: string; bookExt: string; sheetList: (id: string) => string; bookList: (ids: string[]) => string; part: string; partType: string; cachePart: string; cacheType: string; rel: 'slicer' | 'timeline'; cacheRel: 'slicerCache' | 'timelineCache' }> = {
  pivot: {
    sheetExt: '{A8765BA9-456A-4DAB-B4F3-ACF838C121DE}', bookExt: '{BBE1A952-AA13-448E-AADC-164F8A28A991}',
    sheetList: (id) => `<ext uri="{A8765BA9-456A-4dab-B4F3-ACF838C121DE}" xmlns:x14="${X14}"><x14:slicerList><x14:slicer ${id}/></x14:slicerList></ext>`,
    bookList: (ids) => `<ext uri="{BBE1A952-AA13-448e-AADC-164F8A28A991}" xmlns:x14="${X14}"><x14:slicerCaches>${ids.map((id) => `<x14:slicerCache ${id}/>`).join('')}</x14:slicerCaches></ext>`,
    part: 'xl/slicers/slicer', partType: 'application/vnd.ms-excel.slicer+xml', cachePart: 'xl/slicerCaches/slicerCache', cacheType: 'application/vnd.ms-excel.slicerCache+xml', rel: 'slicer', cacheRel: 'slicerCache'
  },
  table: {
    sheetExt: '{3A4CF648-6AED-40F4-86FF-DC5316D8AED3}', bookExt: '{46BE6895-7355-4A93-B00E-2C351335B9C9}',
    sheetList: (id) => `<ext uri="{3A4CF648-6AED-40f4-86FF-DC5316D8AED3}" xmlns:x15="${X15}"><x14:slicerList xmlns:x14="${X14}"><x14:slicer ${id}/></x14:slicerList></ext>`,
    bookList: (ids) => `<ext uri="{46BE6895-7355-4a93-B00E-2C351335B9C9}" xmlns:x15="${X15}"><x15:slicerCaches xmlns:x14="${X14}">${ids.map((id) => `<x14:slicerCache ${id}/>`).join('')}</x15:slicerCaches></ext>`,
    part: 'xl/slicers/slicer', partType: 'application/vnd.ms-excel.slicer+xml', cachePart: 'xl/slicerCaches/slicerCache', cacheType: 'application/vnd.ms-excel.slicerCache+xml', rel: 'slicer', cacheRel: 'slicerCache'
  },
  timeline: {
    sheetExt: '{7E03D99C-DC04-49D9-9315-930204A7B6E9}', bookExt: '{D0CA8CA8-9F24-4464-BF8E-62219DCF47F9}',
    sheetList: (id) => `<ext uri="{7E03D99C-DC04-49d9-9315-930204A7B6E9}" xmlns:x15="${X15}"><x15:timelineRefs><x15:timelineRef ${id}/></x15:timelineRefs></ext>`,
    bookList: (ids) => `<ext uri="{D0CA8CA8-9F24-4464-BF8E-62219DCF47F9}" xmlns:x15="${X15}"><x15:timelineCacheRefs>${ids.map((id) => `<x15:timelineCacheRef ${id}/>`).join('')}</x15:timelineCacheRefs></ext>`,
    part: 'xl/timelines/timeline', partType: 'application/vnd.ms-excel.timeline+xml', cachePart: 'xl/timelineCaches/timelineCache', cacheType: 'application/vnd.ms-excel.timelineCache+xml', rel: 'timeline', cacheRel: 'timelineCache'
  }
}
/**
 * Excel refuses a file whose extensions stand in another order than its own (measured: slicers of
 * tables before slicers of PivotTables). Extensions not named here keep their neighbours.
 */
const EXT_ORDER = [
  // worksheet: rules, validation, sparklines, slicers of PivotTables and of tables, timelines
  '{78C0D931-', '{CCE6A557-', '{05C60535-', '{A8765BA9-', '{3A4CF648-', '{7E03D99C-',
  // workbook: slicers of PivotTables, workbook properties, timelines, slicers of tables
  '{BBE1A952-', '{79F54976-', '{D0CA8CA8-', '{46BE6895-', '{140A7094-'
]
export function inExtOrder<T>(list: T[], uri: (x: T) => string | undefined): T[] {
  let last = -1
  return list.map((x, i) => {
    const at = EXT_ORDER.indexOf((uri(x) ?? '').toUpperCase().slice(0, 10))
    return { x, i, at: at < 0 ? last : (last = at) }
  }).sort((a, b) => a.at - b.at || a.i - b.i).map((e) => e.x)
}
export const extUri = (xml: string): string | undefined => /\buri="([^"]*)"/.exec(xml)?.[1]
export const listKind = (c: Pick<SlicerCache, 'kind' | 'table'>): ListKind => (c.kind === 'timeline' ? 'timeline' : c.table !== undefined ? 'table' : 'pivot')

/** Extensions of a cache: the table it filters, and that items without data are hidden. */
export const TABLE_EXT = '{2F2917AC-EB37-4324-AD4E-5DD8C200BD13}'
export const HIDE_EXT = '{470722E0-AACD-4C17-9CDC-17EF765DBC7E}'

export type Attrs = Record<string, string | undefined>
const EMU = 9525

/** Attributes of a <slicer> or <timeline> (not escaped). `name` is its name in the file. */
export function viewAttrs(kind: SlicerCache['kind'], v: SlicerView, name: string, cache: string, title: string): Attrs {
  const off = (x: false | undefined) => (x === false ? '0' : undefined), caption = v.caption ?? title
  if (kind === 'timeline') {
    const level = String(Math.max(0, TIMELINE_LEVELS.indexOf(v.level ?? 'months')))
    return { name, cache, caption, showHeader: off(v.header), showSelectionLabel: off(v.selectionLabel), showTimeLevel: off(v.levelLabel), showHorizontalScrollbar: off(v.scrollbar), level, selectionLevel: level, scrollPosition: v.scroll === undefined ? undefined : serialToIso(v.scroll), style: v.style }
  }
  return { name, cache, caption, columnCount: v.columns && v.columns !== 1 ? String(v.columns) : undefined, showCaption: off(v.header), style: v.style, lockedPosition: v.fixed ? '1' : undefined, rowHeight: String(Math.round((v.rowHeight ?? SLICER_ROW) * EMU)) }
}
/** Attributes of what a cache lists its items by. */
export const cacheAttrs = (c: Pick<SlicerCache, 'descending' | 'customLists' | 'noData' | 'showDeleted'>): Attrs => ({
  sortOrder: c.descending ? 'descending' : undefined, customListSort: c.customLists === false ? '0' : undefined,
  crossFilter: c.noData === 'plain' ? 'none' : c.noData === 'inPlace' ? 'showItemsWithNoData' : undefined,
  showMissing: c.showDeleted === false ? '0' : undefined
})
