/** `data.slicer` of Claude's shape tool: slicers and timelines. */
import { z } from 'zod'

const name = z.string().min(1).max(255), item = z.string().max(32767)
const day = z.string().regex(/^\d{4}-\d{2}-\d{2}$/, 'Dates are written 2026-12-31.')

/** What is filtered: only for a new one. */
const TARGET = ['table', 'pivot', 'field', 'timeline'] as const
export const FOR_SLICERS = ['toggle', 'columns', 'buttonHeight', 'buttonWidth', 'descending', 'customLists', 'noData', 'showDeleted'] as const
export const FOR_TIMELINES = ['from', 'to', 'level', 'selectionLabel', 'levelLabel', 'scrollbar'] as const
export const slicerPatch = z.strictObject({
  table: name, pivot: name, field: item.min(1), timeline: z.boolean(),
  choose: z.union([z.literal('all'), z.array(item).min(1).max(10000)]), toggle: z.array(item).min(1).max(10000), from: day, to: day, connect: z.array(name).max(1000), overwrite: z.boolean(),
  caption: z.string().max(255).nullable(), style: name.nullable(), header: z.boolean(), columns: z.number().int().min(1).max(20000), buttonHeight: z.number().min(5).max(2000), buttonWidth: z.number().min(4).max(5000),
  descending: z.boolean(), customLists: z.boolean(), noData: z.enum(['last', 'inPlace', 'plain', 'hide']), showDeleted: z.boolean(), formulaName: name,
  level: z.enum(['years', 'quarters', 'months', 'days']), selectionLabel: z.boolean(), levelLabel: z.boolean(), scrollbar: z.boolean(), fixed: z.boolean()
}).partial()
export type SlicerPatch = z.infer<typeof slicerPatch>

export const SLICER_HELP = `slicer: a slicer or timeline. For add: {table or pivot: name, field: column or field, timeline: true for a timeline (PivotTables, date fields)}. For add and update: choose ["West","East"] (only these; "(blank)" for empty; "all" clears the filter), toggle [items], from/to "2026-01-31" (timelines, days included), connect [names of all PivotTables it filters], overwrite (a report that grows may replace cells; asks the user), caption (null = the field), header, style SlicerStyleLight1-6|Dark1-6|Other1-2 or TimeSlicerStyleLight1-6|Dark1-6, columns, buttonHeight, buttonWidth, descending, customLists (sort by them), noData last|inPlace|plain|hide (items without rows), showDeleted (items gone from the source), formulaName, level years|quarters|months|days, selectionLabel, levelLabel, scrollbar, fixed (cannot be moved by hand). list with one id shows its items`
export const targetGiven = (p: SlicerPatch): boolean => TARGET.some((k) => p[k] !== undefined)
