/** Slicers and timelines in the window: choosing, the commands of their tab and menus, and where they can be inserted. */
import { create } from 'zustand'
import { tableAt } from '@core/model/tables'
import type { SlicerPick, SlicerTarget } from '@core/commands'
import { slicerCache } from '@core/slicers/state'
import { TIMELINE_LEVELS, type SlicerCache, type SlicerView, type TimelineLevel } from '@core/slicers/types'
import { LEVEL_NAMES } from '@core/slicers/render'
import type { ShapeDef } from '@core/shapes/types'
import { activePivot, report, tryPivot } from '../analysis/pivotCalls'
import { register } from '../commands/registry'
import { cmd } from '../host/cmd'
import { docCall } from '../host/route'
import { selectedObjects, useObjects } from '../objects/state'
import { useDoc } from '../state/doc'
import { selectedSheet } from '../state/selectors'
import { useUi, type MenuItem } from '../state/ui'

/** Slicers whose Multi-Select button is pressed; as in Excel not part of the document. */
export const useSlicerUi = create<{ multi: ReadonlySet<string> }>(() => ({ multi: new Set() }))
export const toggleMulti = (id: string): void => useSlicerUi.setState(({ multi }) => { const next = new Set(multi); if (!next.delete(id)) next.add(id); return { multi: next } })

export interface SlicerObject { sheetId: string; shape: ShapeDef & { slicer: SlicerView }; cache: SlicerCache | undefined }
/** The selected slicers and timelines, the leading one last; null when something else is selected too. */
export function selectedSlicers(): SlicerObject[] | null {
  const s = selectedObjects(), wb = useDoc.getState().workbook
  if (!s || !s.refs.every((r) => r.kind === 'shape' && r.obj.slicer)) return null
  return s.refs.map((r) => { const shape = r.obj as SlicerObject['shape']; return { sheetId: s.sheetId, shape, cache: slicerCache(wb, shape.slicer.cache) } })
}
const one = (): SlicerObject | null => { const s = selectedSlicers(); return s?.length === 1 ? s[0] : null }

const boxOf = (id: string) => { const all = [...document.querySelectorAll<HTMLElement>(`.obj[data-oid="${id}"] .slicer-scroll`)]; return all.find((e) => e.closest('.grid-host')?.contains(document.querySelector('.obj-focus'))) ?? all[0] }
/** The keys go to the items of this slicer. */
export const inSlicer = (id: string): boolean => !!document.activeElement?.closest(`.obj[data-oid="${id}"] .slicer`)
export const enterSlicer = (id: string): boolean => { const el = boxOf(id); el?.focus({ preventScroll: true }); return !!el }

export function choose(sheetId: string, id: string, pick: SlicerPick): Promise<unknown> {
  return tryPivot((force) => docCall(useDoc.getState().workbook, 'cmd', 'pickSlicer', cmd.pickSlicer, [sheetId, id, pick, { force }]))
}
export function showLevel(sheetId: string, id: string, level: TimelineLevel, scroll?: number): void {
  try { cmd.showTimeline(useDoc.getState().workbook, sheetId, id, { level, scroll }) } catch (e) { report(e) }
}
export const levelItems = (now: TimelineLevel | undefined, go: (l: TimelineLevel) => void): MenuItem[] => TIMELINE_LEVELS.map((l) => ({ label: LEVEL_NAMES[l][0] + LEVEL_NAMES[l].slice(1).toLowerCase(), checked: l === (now ?? 'months'), action: () => go(l) }))

/** What a new slicer would filter: the table or PivotTable at the active cell. */
export function slicerTarget(): (SlicerTarget & { sheetId: string }) | null {
  const p = activePivot(), s = useDoc.getState()
  if (p) return p.pivot.readOnly ? null : { pivot: p.pivot.id, sheetId: s.activeSheetId }
  const t = tableAt(selectedSheet(s), s.selection.active.row, s.selection.active.col)
  return t ? { table: t.id, sheetId: s.activeSheetId } : null
}
export function openInsert(timeline: boolean, target = slicerTarget(), field?: string): void {
  if (!target || (timeline && 'table' in target)) return void useUi.getState().showMessage('Mythra Ledger', timeline ? 'Select a cell of a PivotTable with a date field first. Timelines filter PivotTables.' : 'Select a cell of a table or PivotTable first. Slicers filter those.')
  useUi.getState().openDialog({ type: 'insertSlicers', target, timeline, field })
}
/** One field, without asking ("Add as Slicer"). */
export async function addSlicer(target: SlicerTarget & { sheetId: string }, fields: string[], timeline: boolean): Promise<boolean> {
  const { sheetId, ...what } = target, wb = useDoc.getState().workbook
  try {
    const ids = await docCall(wb, 'cmd', 'insertSlicers', cmd.insertSlicers, [sheetId, { target: what, fields, timeline }])
    const { selectMade } = await import('../objects/state')
    selectMade(sheetId, ids, 'shape')
    useUi.getState().set({ ribbonTab: timeline ? 'timeline' : 'slicer' })
    return true
  } catch (e) { report(e); return false }
}

/** Change how all selected slicers look. */
export function changeView(patch: Partial<Omit<SlicerView, 'cache'>>, label = 'Format slicer'): void {
  const s = selectedSlicers()
  if (s) try { cmd.setSlicerView(useDoc.getState().workbook, s[0].sheetId, s.map((x) => x.shape.id), patch, { label }) } catch (e) { report(e) }
}

export function registerSlicerActions(): void {
  const dialog = (type: 'slicerSettings' | 'slicerConnections') => () => { const s = one(); if (s) useUi.getState().openDialog({ type, sheetId: s.sheetId, id: s.shape.id }) }
  register([
    { id: 'insert.slicer', label: 'Slicer', run: () => openInsert(false) },
    { id: 'insert.timeline', label: 'Timeline', run: () => openInsert(true) },
    { id: 'pivot.connections', label: 'Filter Connections', enabled: () => !!activePivot(), run: () => { const p = activePivot(); if (p) useUi.getState().openDialog({ type: 'pivotConnections', sheetId: p.sheetId, pivotId: p.pivot.id }) } },
    { id: 'slicer.settings', label: 'Slicer Settings', enabled: () => !!one()?.cache, run: dialog('slicerSettings') },
    { id: 'slicer.connections', label: 'Report Connections', enabled: () => !!one()?.cache?.pivots, run: dialog('slicerConnections') },
    { id: 'slicer.clear', label: 'Clear Filter', shortcut: 'Alt+C', enabled: () => !!one()?.cache, run: () => { const s = one(); if (s) return choose(s.sheetId, s.shape.id, 'clear').then(() => {}) } },
    { id: 'slicer.multi', label: 'Multi-Select', shortcut: 'Alt+S', enabled: () => one()?.cache?.kind === 'slicer', run: () => { const s = one(); if (s) toggleMulti(s.shape.id) } },
    { id: 'slicer.style', label: 'Slicer Style', enabled: () => !!selectedSlicers(), run: (arg) => changeView({ style: (arg as string) || undefined }, 'Slicer style') }
  ])
}

/** What the menu of a slicer has besides that of every object. */
export function slicerItems(): MenuItem[] {
  const s = one()
  if (!s) return []
  const line = s.cache?.kind === 'timeline', c = (label: string, command: string, shortcut?: string): MenuItem => ({ label, command, shortcut })
  return [
    ...(line ? [] : [c('Multi-Select', 'slicer.multi', 'Alt+S')]), c(`Clear Filter from “${cmd.slicerTitle(useDoc.getState().workbook, s.cache ?? ({ field: '' } as SlicerCache))}”`, 'slicer.clear', 'Alt+C'),
    { separator: true },
    ...(s.cache?.pivots ? [c('Report Connections…', 'slicer.connections')] : []),
    c(line ? 'Timeline Settings…' : 'Slicer Settings…', 'slicer.settings')
  ]
}
/** Keys while a slicer is selected as an object. */
export function slicerKey(e: Pick<KeyboardEvent, 'key' | 'code' | 'altKey' | 'ctrlKey' | 'metaKey' | 'shiftKey'>, id: string): boolean {
  const s = one()
  if (!s || s.shape.id !== id || e.ctrlKey || e.metaKey) return false
  if (e.altKey && !e.shiftKey) {
    // By place: on a Mac Option+S types a letter.
    if (e.code === 'KeyS') { if (s.cache?.kind === 'slicer') toggleMulti(id); return true }
    if (e.code === 'KeyC') { void choose(s.sheetId, id, 'clear'); return true }
    return false
  }
  return !e.altKey && (e.key === 'Enter' || e.key === 'F2' || e.key === ' ') && enterSlicer(id)
}
export const isSlicerSelected = (): boolean => !!useObjects.getState().selected && !!selectedSlicers()
