/**
 * Selection state for drawing objects (charts, pictures). Kept apart from the cell selection:
 * selecting a cell deselects the object, and switching sheets clears it.
 */
import { create } from 'zustand'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { findObject, type ObjectKind } from '@core/commands/objects'
import type { ChartDef, ImageDef } from '@core/model/types'

export interface ObjectSelection {
  sheetId: string
  id: string
  kind: ObjectKind
}

/** A copied / cut chart or picture: a snapshot, so it can be pasted after its source is gone. */
export interface ObjectClip {
  kind: ObjectKind
  obj: ChartDef | ImageDef
  sheetId: string
  cut: boolean
  /** Times pasted (each further paste of a copy is offset a little more). */
  pastes: number
  /** Text placed on the system clipboard; a different text there means something newer was copied elsewhere. */
  marker: string
}

interface ObjectsState {
  selected: ObjectSelection | null
  /** Object copied with Ctrl+C / Ctrl+X; cleared when cells are copied. */
  clipboard: ObjectClip | null
  select(sel: ObjectSelection | null): void
}

export const useObjects = create<ObjectsState>((set) => ({
  selected: null,
  clipboard: null,
  select: (selected) => set({ selected })
}))

/** The selected object if it still exists on the active sheet. */
export function selectedObject(): (ObjectSelection & { obj: NonNullable<ReturnType<typeof findObject>>['obj'] }) | null {
  const sel = useObjects.getState().selected
  if (!sel) return null
  const doc = useDoc.getState()
  if (sel.sheetId !== doc.activeSheetId) return null
  const found = findObject(doc.workbook, sel.sheetId, sel.id)
  return found ? { ...sel, kind: found.kind, obj: found.obj } : null
}

let installed = false
/** Clear the object selection when the cell selection, sheet or document changes. */
export function installObjectSelectionTracking(): void {
  if (installed) return
  installed = true
  useDoc.subscribe((s, prev) => {
    const cur = useObjects.getState().selected
    if (!cur) return
    if (s.selection !== prev.selection || s.activeSheetId !== prev.activeSheetId || s.workbook !== prev.workbook) {
      useObjects.getState().select(null)
      return
    }
    // Deleted (or undone) objects drop their selection.
    if (s.version !== prev.version && !findObject(s.workbook, cur.sheetId, cur.id)) useObjects.getState().select(null)
  })
  // Copying cells supersedes a copied object (and vice versa, see copyObject).
  useUi.subscribe((s, prev) => {
    if (s.clip && s.clip !== prev.clip && useObjects.getState().clipboard) useObjects.setState({ clipboard: null })
  })
  // Leave a contextual ribbon tab when its object goes away.
  useObjects.subscribe((s, prev) => {
    if (prev.selected && !s.selected) {
      const tab = useUi.getState().ribbonTab
      if (tab === 'chartDesign' || tab === 'chartFormat' || tab === 'pictureFormat') useUi.getState().set({ ribbonTab: 'insert' })
    }
  })
}
