/**
 * Selection state for drawing objects (charts, pictures, shapes). Kept apart from the cell
 * selection: selecting a cell deselects the objects, and switching sheets clears them.
 */
import { create } from 'zustand'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { findObject, type CopiedObjects, type ObjectKind } from '@core/commands/objects'
import type { ObjectRef } from '@core/shapes/place'
import type { ControlType, ShapeDef } from '@core/shapes/types'

export interface ObjectSelection {
  sheetId: string
  id: string
  kind: ObjectKind
}

/** Copied / cut objects: a snapshot, so they can be pasted after their source is gone. */
export interface ObjectClip {
  objects: CopiedObjects
  sheetId: string
  cut: boolean
  /** Times pasted (each further paste of a copy is offset a little more). */
  pastes: number
  /** Text placed on the system clipboard; a different text there means something newer was copied elsewhere. */
  marker: string
}

/** What the next drag on the sheet draws. */
export type Tool =
  | { kind: 'shape'; shape: Pick<ShapeDef, 'kind' | 'geom' | 'textBox'> & Partial<ShapeDef>; label: string }
  | { kind: 'control'; type: ControlType; label: string }
  | { kind: 'freeform'; closed?: boolean; label: string }
  | { kind: 'scribble'; label: string }

export type ObjectPane = 'format' | 'selection'

interface ObjectsState {
  /** The object that leads the selection (the one whose handles were used last). */
  selected: ObjectSelection | null
  /** All selected objects, the leading one among them. */
  ids: readonly string[]
  /** Objects copied with Ctrl+C / Ctrl+X; cleared when cells are copied. */
  clipboard: ObjectClip | null
  tool: Tool | null
  /** Shape whose text is being edited in place; `typed` starts it with that text. */
  editing: { sheetId: string; id: string; typed?: string; all?: boolean; at?: { x: number; y: number } } | null
  pane: ObjectPane | null
  /** Part of the Format pane to show first. */
  section?: string
  select(sel: ObjectSelection | null, ids?: readonly string[]): void
}

export const useObjects = create<ObjectsState>((set) => ({
  selected: null,
  ids: [],
  clipboard: null,
  tool: null,
  editing: null,
  pane: null,
  select: (selected, ids) => set({ selected, ids: selected ? ids ?? [selected.id] : [], editing: null })
}))

/** The selected object if it is the only one and still exists on the active sheet. */
export function selectedObject(): (ObjectSelection & { obj: ObjectRef['obj'] }) | null {
  const { selected: sel, ids } = useObjects.getState()
  if (!sel || ids.length > 1) return null
  const doc = useDoc.getState()
  if (sel.sheetId !== doc.activeSheetId) return null
  const found = findObject(doc.workbook, sel.sheetId, sel.id)
  return found ? { ...sel, kind: found.kind, obj: found.obj } : null
}

/** Everything that is selected on the active sheet; the leading object last. */
export function selectedObjects(): { sheetId: string; refs: ObjectRef[] } | null {
  const { selected: sel, ids } = useObjects.getState(), doc = useDoc.getState()
  if (!sel || sel.sheetId !== doc.activeSheetId) return null
  const refs = [...ids.filter((id) => id !== sel.id), sel.id].flatMap((id) => findObject(doc.workbook, sel.sheetId, id) ?? [])
  return refs.length ? { sheetId: sel.sheetId, refs } : null
}
/** The same as a hook. */
export function useSelectedObjects(): ReturnType<typeof selectedObjects> {
  useObjects((s) => s.ids)
  useObjects((s) => s.selected)
  useDoc((s) => s.version)
  useDoc((s) => s.activeSheetId)
  return selectedObjects()
}

/** Select these objects of a sheet, the last one leading. */
export function selectIds(sheetId: string, ids: readonly string[]): void {
  const wb = useDoc.getState().workbook, there = ids.flatMap((id) => { const f = findObject(wb, sheetId, id); return f ? [{ id, kind: f.kind }] : [] }), last = there.at(-1)
  useObjects.getState().select(last ? { sheetId, ...last } : null, there.map((x) => x.id))
}
/** Select objects that a command just made; on the DocumentHost they may not be there yet. */
export function selectMade(sheetId: string, ids: readonly string[], kind: ObjectKind): void {
  const id = ids.at(-1)
  if (!id) return
  made = { ids: new Set(ids), until: Date.now() + 3000 }
  useObjects.getState().select({ sheetId, id, kind }, ids)
}
/** Objects a command on the DocumentHost is making: they are not gone, only not there yet. */
let made: { ids: Set<string>; until: number } | null = null
export const isComing = (id: string | undefined): boolean => !!id && !!made?.ids.has(id) && Date.now() <= made.until

const TABS = new Set(['chartDesign', 'chartFormat', 'pictureFormat', 'shapeFormat', 'slicer', 'timeline'])
let installed = false
/** Clear the object selection when the cell selection, sheet or document changes. */
export function installObjectSelectionTracking(): void {
  if (installed) return
  installed = true
  useDoc.subscribe((s, prev) => {
    const { selected: cur, ids, tool } = useObjects.getState()
    if (tool && (s.activeSheetId !== prev.activeSheetId || s.workbook !== prev.workbook)) useObjects.setState({ tool: null })
    if (!cur) return
    if (s.selection !== prev.selection || s.activeSheetId !== prev.activeSheetId || s.workbook !== prev.workbook) {
      useObjects.getState().select(null)
      return
    }
    // Deleted (or undone) objects drop their selection.
    if (s.version !== prev.version) {
      if (made && Date.now() > made.until) made = null
      const left = ids.filter((id) => { const there = !!findObject(s.workbook, cur.sheetId, id); if (there) made?.ids.delete(id); return there || made?.ids.has(id) })
      if (left.length !== ids.length) selectIds(cur.sheetId, left)
    }
  })
  // Copying cells supersedes a copied object (and vice versa, see copyObjects).
  useUi.subscribe((s, prev) => {
    if (s.clip && s.clip !== prev.clip && useObjects.getState().clipboard) useObjects.setState({ clipboard: null })
    if (s.editing && !prev.editing) useObjects.setState({ tool: null })
  })
  // Leave a contextual ribbon tab when its object goes away.
  useObjects.subscribe((s, prev) => {
    if (prev.selected && !s.selected) {
      if (TABS.has(useUi.getState().ribbonTab)) useUi.getState().set({ ribbonTab: 'insert' })
    }
  })
}
