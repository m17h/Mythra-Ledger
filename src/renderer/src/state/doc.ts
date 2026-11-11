/**
 * Document session state shared by the grid UI and the Claude panel.
 * OWNED BY: UI agent (may extend; must keep this exported contract stable).
 */
import { create } from 'zustand'
import type { RangeAddress, CellAddress } from '@core/model/address'
import { Workbook, type ChangeSet } from '@core/model/workbook'
import { createEngine } from '@core/engine'

export interface Selection {
  /** The active cell (where typing goes). */
  active: CellAddress
  /** One or more selected ranges (Ctrl+click multi-select). The last contains `active`. */
  ranges: RangeAddress[]
}

export interface DocState {
  workbook: Workbook
  activeSheetId: string
  selection: Selection
  filePath: string | null
  dirty: boolean
  /** Bumped on every workbook change so React subscribers re-render. */
  version: number
  /**
   * Replace the document. `unsaved`: the workbook has never been saved anywhere (a recovered
   * AutoRecover copy), so it stays dirty, even after undoing every edit, until a successful save.
   */
  setWorkbook(wb: Workbook, filePath?: string | null, opts?: { unsaved?: boolean }): void
  setActiveSheet(id: string): void
  setSelection(sel: Selection): void
  markSaved(filePath: string): void
  // ----- extensions (UI agent) -----
  /** The most recent ChangeSet (null after setWorkbook). */
  lastChange: ChangeSet | null
  /** Bumped when row/col sizes or hidden state may have changed (any sheet). */
  layoutVersion: number
  /** Remembered selection per sheet (restored when switching sheets). */
  sheetSelections: Record<string, Selection>
}

function newWorkbook(): Workbook {
  const wb = new Workbook()
  createEngine(wb)
  return wb
}

type ChangeHook = (cs: ChangeSet, wb: Workbook) => void
const changeHooks = new Set<ChangeHook>()
/** Subscribe to every workbook change of the current document (survives setWorkbook). */
export function onDocChange(hook: ChangeHook): () => void {
  changeHooks.add(hook)
  return () => changeHooks.delete(hook)
}

let unsubscribe: (() => void) | null = null

const origin = { row: 0, col: 0 }
const defaultSel = (): Selection => ({ active: origin, ranges: [{ start: origin, end: origin }] })

export const useDoc = create<DocState>((set, get) => {
  const wb = newWorkbook()
  // Identity, not history depth/version: undo can revisit a saved cursor, while
  // a new edit after undo creates a different branch at the same depth.
  let savedToken = wb.historyToken
  /** True until markSaved for documents with no saved baseline (recovered files). */
  let unsavedBaseline = false
  const listen = (w: Workbook) => {
    unsubscribe?.()
    unsubscribe = w.on((cs) => {
      const st = get()
      const activeStillExists = w.getSheet(st.activeSheetId)
      const layoutTouched = cs.layout.size > 0 || cs.sheetProps.size > 0 || cs.structural.length > 0 || cs.sheetList
      set({
        version: st.version + 1,
        dirty: unsavedBaseline || w.historyToken !== savedToken,
        lastChange: cs,
        layoutVersion: layoutTouched ? st.layoutVersion + 1 : st.layoutVersion,
        activeSheetId: activeStillExists ? st.activeSheetId : (w.sheets.find((s) => !s.props.hidden) ?? w.sheets[0]).id
      })
      for (const h of changeHooks) {
        try {
          h(cs, w)
        } catch (err) {
          console.error('doc change hook failed', err)
        }
      }
    })
  }
  listen(wb)
  return {
    workbook: wb,
    activeSheetId: wb.sheets[0].id,
    selection: defaultSel(),
    filePath: null,
    dirty: false,
    version: 0,
    lastChange: null,
    layoutVersion: 0,
    sheetSelections: {},
    setWorkbook(w, filePath = null, opts) {
      if (!w.engine) createEngine(w)
      savedToken = w.historyToken
      unsavedBaseline = !!opts?.unsaved
      listen(w)
      const first = w.sheets.find((s) => !s.props.hidden) ?? w.sheets[0]
      set({
        workbook: w,
        activeSheetId: first.id,
        filePath,
        dirty: unsavedBaseline,
        version: get().version + 1,
        layoutVersion: get().layoutVersion + 1,
        lastChange: null,
        sheetSelections: {},
        selection: defaultSel()
      })
    },
    setActiveSheet: (id) => {
      const st = get()
      if (id === st.activeSheetId) return
      const saved = { ...st.sheetSelections, [st.activeSheetId]: st.selection }
      set({ activeSheetId: id, sheetSelections: saved, selection: saved[id] ?? defaultSel() })
    },
    setSelection: (selection) => set({ selection }),
    markSaved: (filePath) => {
      savedToken = get().workbook.historyToken
      unsavedBaseline = false
      set({ filePath, dirty: false })
    }
  }
})

/** Convenience accessors (non-reactive). */
export function activeSheet() {
  const st = useDoc.getState()
  return st.workbook.getSheet(st.activeSheetId) ?? st.workbook.sheets[0]
}
