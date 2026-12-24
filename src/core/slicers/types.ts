/**
 * Slicers and timelines. A slicer cache (WorkbookProps.slicers) says WHAT is filtered: a field of one
 * or more PivotTables, or a column of a table. Its views are drawing objects of kind 'slicer'
 * (SheetProps.shapes); one cache can have several.
 *
 * What is selected is stored in neither: it is the filter of the PivotTables or of the table itself
 * (state.ts reads it, commands/slicers.ts changes it), so a slicer, the filter menus, undo and
 * refresh can never disagree.
 */
import type { CellValue, FontStyle } from '../model/types'

export interface SlicerCache {
  id: string
  /** Name for formulas, unique in the workbook, e.g. "Slicer_Region". */
  name: string
  kind: 'slicer' | 'timeline'
  /** PivotTables (ids) it filters, and the field. Ids of PivotTables that are gone may stay; with the last one the slicer goes. */
  pivots?: string[]
  field?: string
  /** The table (id) it filters, and the id of the column (TableDef.columns[].id). */
  table?: string
  column?: string
  /** Largest first. */
  descending?: boolean
  /** false: months and weekdays sort by the alphabet. */
  customLists?: false
  /** Items no row is left for: hidden, or shown like the others, or marked but left in their place. Default: marked, at the end. */
  noData?: 'hide' | 'plain' | 'inPlace'
  /** false: items deleted from the source data are left out. */
  showDeleted?: false
  /** Values the field has or had (slicers/deleted.ts). */
  seen?: CellValue[]
  /** The part of the opened file it comes from. */
  native?: { part: string }
}

export type TimelineLevel = 'years' | 'quarters' | 'months' | 'days'
export const TIMELINE_LEVELS: readonly TimelineLevel[] = ['years', 'quarters', 'months', 'days']

/** What a drawing object of kind 'slicer' shows of its cache. */
export interface SlicerView {
  cache: string
  /** Its name among the slicers of the workbook, when that is not the object's name. */
  name?: string
  /** Absent: the name of the field, also after that is renamed. */
  caption?: string
  /** Name of a built-in or custom style; absent = the first light one. */
  style?: string
  /** false: no header. */
  header?: false
  columns?: number
  /** Height of a button, px at zoom 1 (default 27). */
  rowHeight?: number
  /** Moving and sizing are switched off (Position and Layout). */
  fixed?: true
  /** Only for timelines. */
  level?: TimelineLevel
  /** Date (serial) at the left edge. */
  scroll?: number
  selectionLabel?: false
  levelLabel?: false
  scrollbar?: false
}

export const SLICER_ROW = 27

/** Look of one part of a slicer or timeline. Colours are colours of the model. */
export interface SlicerLook { fill?: string; border?: string; color?: string; bold?: boolean; italic?: boolean; font?: Pick<FontStyle, 'name' | 'size'> }
export type SlicerPart = 'whole' | 'header' | 'onData' | 'offData' | 'onNone' | 'offNone'
  /** Timelines. */
  | 'selection' | 'level' | 'period1' | 'period2' | 'blockOn' | 'blockOff' | 'blockSpace'
/** A slicer or timeline style of the opened file. */
export interface SlicerStyle { name: string; kind: 'slicer' | 'timeline'; parts: Partial<Record<SlicerPart, SlicerLook>> }
