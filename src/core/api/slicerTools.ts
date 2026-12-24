/** Slicers and timelines for Claude's shape tool: `data.slicer` of a drawing object. Thin wrappers over the commands the ribbon uses. */
import * as cmd from '../commands'
import type { SlicerSettings, SlicerPick } from '../commands/slicers'
import { serialToIso } from '../io/pivot/xml'
import { dateToSerial } from '../model/dates'
import type { Sheet } from '../model/sheet'
import { findTable } from '../model/tables'
import type { Workbook } from '../model/workbook'
import { fieldLabels } from '../pivot/fieldFilter'
import { readPivotSource } from '../pivot/source'
import type { ShapeDef } from '../shapes/types'
import { SLICER_STYLES, TIMELINE_STYLES } from '../slicers/looks'
import { columnItems, connectedPivots, slicedColumn, slicerCache, slicerData } from '../slicers/state'
import type { SlicerCache, SlicerView } from '../slicers/types'
import { FOR_SLICERS, FOR_TIMELINES, type SlicerPatch } from './slicerSchemas'

type Json = Record<string, unknown>
const opts = { origin: 'claude' as const }
const given = (o: Json): Json => Object.fromEntries(Object.entries(o).filter(([, v]) => v !== undefined))
const iso = (serial: number | undefined): string | undefined => (serial === undefined ? undefined : serialToIso(serial).slice(0, 10))

/** What a slicer or timeline filters and what is chosen in it; `whole`: also its items and how it looks. */
export function slicerBrief(wb: Workbook, shape: ShapeDef, whole = false): Json {
  const c = slicerCache(wb, shape.slicer!.cache), d = c && slicerData(wb, [c.id])[c.id]
  if (!c || !d) return {}
  const on = d.items.filter((x) => x.on), hit = c.table !== undefined ? findTable(wb, c.table) : null
  return given({
    field: d.title, table: hit?.table.name, pivots: c.pivots && connectedPivots(wb, c).map((x) => x.pivot.name), filtered: d.filtered, off: d.off,
    items: d.items.length || undefined, chosen: c.kind === 'slicer' && d.filtered ? on.slice(0, 50).map((x) => x.text) : undefined, from: iso(d.line?.from), to: iso(d.line?.to),
    ...(whole ? { ...(d.line ? { data: { from: iso(d.line.min), to: iso(d.line.max) } } : { allItems: d.items.slice(0, 1000).map((x) => x.text), withoutRows: d.items.filter((x) => !x.data).slice(0, 1000).map((x) => x.text) }), formulaName: c.name, descending: c.descending, customLists: c.customLists, noData: c.noData, showDeleted: c.showDeleted !== false } : {})
  })
}

/** The items meant, as the filter calls them. */
function labels(wb: Workbook, c: SlicerCache, wanted: readonly string[]): string[] {
  const known = new Map<string, string>(), add = (key: string, label: string) => { if (!known.has(key.toLowerCase())) known.set(key.toLowerCase(), label) }
  const at = slicedColumn(wb, c)
  if (at) for (const x of columnItems(wb, at.sheet, at.table, at.index)) add(x.text, x.text)
  else for (const { pivot } of connectedPivots(wb, c)) for (const l of fieldLabels(pivot, readPivotSource(wb, pivot.source), c.field!)) add(l, l)
  for (const x of slicerData(wb, [c.id])[c.id].items) add(x.text, x.label)
  return wanted.map((w) => {
    const label = known.get(w.toLowerCase())
    if (label === undefined) throw new Error(`There is no item “${w.slice(0, 100)}” in this ${c.kind}.`)
    return label
  })
}
function serial(text: string): number {
  const [y, m, d] = text.split('-').map(Number), at = new Date(Date.UTC(y, m - 1, d))
  if (y < 1900 || at.getUTCMonth() !== m - 1 || at.getUTCDate() !== d) throw new Error(`There is no day ${text}.`)
  return dateToSerial(y, m, d)
}

/** The new object; `by`: moved from its usual place beside the data. */
export function addSlicer(wb: Workbook, s: Sheet, p: SlicerPatch, place: { at?: { x: number; y: number }; by?: { x: number; y: number } }): string {
  if ((p.table === undefined) === (p.pivot === undefined)) throw new Error('data.slicer needs a table or a pivot, and the field.')
  if (p.field === undefined) throw new Error('data.slicer.field is required.')
  const table = p.table === undefined ? undefined : findTable(wb, p.table), pivot = p.pivot === undefined ? null : cmd.findPivot(wb, p.pivot)
  if (p.table !== undefined && !table) throw new Error(`Table not found: ${p.table}.`)
  if (p.pivot !== undefined && !pivot) throw new Error(`PivotTable not found: ${p.pivot}.`)
  return cmd.insertSlicers(wb, s.id, { target: table ? { table: table.table.id } : { pivot: pivot!.pivot.id }, fields: [p.field], timeline: p.timeline, ...place }, opts)[0]
}

/** Everything of `p` but what makes a new one, on a slicer that exists. */
export function changeSlicer(wb: Workbook, s: Sheet, id: string, p: SlicerPatch, objectName?: string): void {
  const shape = s.props.shapes!.find((x) => x.id === id)!, now = (): SlicerCache => { const c = slicerCache(wb, shape.slicer!.cache); if (!c) throw new Error('This slicer is not connected to anything.'); return c }
  const line = now().kind === 'timeline', wrong = (line ? FOR_SLICERS : FOR_TIMELINES).find((k) => p[k] !== undefined), force = p.overwrite
  if (wrong) throw new Error(`data.slicer.${wrong} is not for ${line ? 'timelines' : 'slicers'}.`)
  if (line && Array.isArray(p.choose)) throw new Error('A timeline is filtered with from and to.')
  if ([p.choose, p.toggle, p.from ?? p.to].filter((x) => x !== undefined).length > 1) throw new Error('Give one of choose, toggle, or from and to.')
  const styles = [...(line ? TIMELINE_STYLES : SLICER_STYLES).flatMap((g) => g.names), ...(wb.props.slicerStyles ?? []).filter((x) => x.kind === now().kind).map((x) => x.name)]
  if (p.style && !styles.includes(p.style)) throw new Error(`Unknown style ${p.style}. There are ${styles.join(', ')}.`)

  const flag = (v: boolean | undefined, k: 'header' | 'selectionLabel' | 'levelLabel' | 'scrollbar') => (v === undefined ? {} : { [k]: v ? undefined : false })
  const settings: SlicerSettings = { ...(p.formulaName !== undefined ? { name: p.formulaName } : {}), ...(p.descending !== undefined ? { descending: p.descending || undefined } : {}), ...(p.customLists !== undefined ? { customLists: p.customLists ? undefined : false } : {}), ...(p.noData !== undefined ? { noData: p.noData === 'last' ? undefined : p.noData } : {}), ...(p.showDeleted !== undefined ? { showDeleted: p.showDeleted ? undefined : false } : {}) }
  const look: Partial<Omit<SlicerView, 'cache'>> = {
    ...(p.caption !== undefined ? { caption: p.caption ?? undefined } : {}), ...(p.style !== undefined ? { style: p.style ?? undefined } : {}), ...(p.columns !== undefined ? { columns: p.columns } : {}), ...(p.buttonHeight !== undefined ? { rowHeight: p.buttonHeight } : {}),
    ...(p.fixed !== undefined ? { fixed: p.fixed || undefined } : {}), ...flag(p.header, 'header'), ...flag(p.selectionLabel, 'selectionLabel'), ...flag(p.levelLabel, 'levelLabel'), ...flag(p.scrollbar, 'scrollbar')
  }
  if (Object.keys(settings).length || objectName !== undefined) cmd.setSlicerSettings(wb, s.id, id, settings, objectName === undefined ? undefined : { objectName }, opts)
  if (Object.keys(look).length) cmd.setSlicerView(wb, s.id, [id], look, opts)
  if (p.buttonWidth !== undefined) cmd.setButtonWidth(wb, s.id, [id], p.buttonWidth, opts)
  if (p.level !== undefined) cmd.showTimeline(wb, s.id, id, { level: p.level }, opts)
  if (p.connect) {
    const pivots = p.connect.map((x) => { const hit = cmd.findPivot(wb, x); if (!hit) throw new Error(`PivotTable not found: ${x}.`); return hit.pivot.id })
    cmd.connectSlicer(wb, now().id, [...new Set(pivots)], { ...opts, force })
  }
  let pick: SlicerPick | undefined
  if (p.choose !== undefined) pick = p.choose === 'all' ? 'clear' : { items: labels(wb, now(), p.choose) }
  else if (p.toggle) pick = { items: labels(wb, now(), p.toggle), toggle: true }
  else if (p.from !== undefined || p.to !== undefined) {
    const all = slicerData(wb, [now().id])[now().id].line
    if (!all) throw new Error('This timeline is not connected to a PivotTable.')
    pick = { from: p.from === undefined ? all.min : serial(p.from), to: p.to === undefined ? all.max : serial(p.to) }
    if (pick.from > pick.to) throw new Error('data.slicer.from is after to.')
  }
  if (pick) cmd.pickSlicer(wb, s.id, id, pick, { ...opts, force })
}
