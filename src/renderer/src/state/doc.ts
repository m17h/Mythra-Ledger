/**
 * Document session state shared by the grid UI and the Claude panel.
 * OWNED BY: UI agent (may extend; must keep this exported contract stable).
 */
import { create } from 'zustand'
import type { RangeAddress, CellAddress } from '@core/model/address'
import { Workbook, type ChangeSet } from '@core/model/workbook'
import { isSelectable } from '@core/model/protection'
import { createEngine } from '@core/engine'
import { docHostEnabled } from '../host/flag'
import { adoptWorkbook, startHost } from '../host/session'
import { ViewWorkbook } from '../host/viewWorkbook'
import { hostClient } from '../host/current'
import { isDocumentLoading } from '../files/loadingState'
import { onRegionChange, userRegion } from '@core/locale/region'
import { connect, isAttached } from '../windows/attached'
import { viewFromFile } from '../windows/fileView'
import { useUi } from './ui'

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
  /**
   * The document was saved at `filePath`. `token` (IO agent): the workbook's historyToken captured
   * when the save's snapshot was taken; edits made while a background save was writing stay dirty.
   */
  markSaved(filePath: string, token?: object): void
  /** Something outside the undo history changed (the file's password): unsaved until the next save. */
  markUnsaved(): void
  /** A second window on the document: where it is and whether it is saved is known to the first one. */
  follow(doc: { filePath: string | null; dirty: boolean }): void
  // ----- extensions (UI agent) -----
  /** The most recent ChangeSet (null after setWorkbook). */
  lastChange: ChangeSet | null
  /** Bumped when row/col sizes or hidden state may have changed (any sheet). */
  layoutVersion: number
  /** Remembered selection per sheet (restored when switching sheets). */
  sheetSelections: Record<string, Selection>
}

function newWorkbook(): Workbook {
  if (isAttached()) connect()
  // Experimental DocumentHost: the document lives in a worker; this is its view replica.
  if (docHostEnabled()) return startHost(() => useDoc)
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
  let following = false
  const listen = (w: Workbook) => {
    unsubscribe?.()
    unsubscribe = w.on((cs) => {
      const st = get()
      const activeStillExists = w.getSheet(st.activeSheetId)
      const layoutTouched = cs.layout.size > 0 || cs.sheetProps.size > 0 || cs.structural.length > 0 || cs.sheetList
      // A file streaming in (progressive open) commits 'import' batches that move historyToken; they
      // are part of the loaded file, not edits. Keep a clean document clean across them.
      if (cs.origin === 'import' && !st.dirty && !unsavedBaseline) savedToken = w.historyToken
      if (cs.trial) return set({ version: st.version + 1, layoutVersion: st.layoutVersion + 1 })
      set({
        version: st.version + 1,
        dirty: following ? st.dirty : unsavedBaseline || w.historyToken !== savedToken,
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
      // DocumentHost: an ordinary workbook becomes the host's document; its replica arrives with
      // the reset (synchronously in-process, after a load in the worker).
      if (docHostEnabled() && !(w instanceof ViewWorkbook)) {
        void adoptWorkbook(w, filePath, opts).catch((e) => console.error('Could not hand the workbook to the document host', e))
        return
      }
      if (!w.engine) createEngine(w)
      savedToken = w.historyToken
      unsavedBaseline = !!opts?.unsaved
      listen(w)
      // As the file was left; what is not read yet follows (windows/fileWindows.ts).
      const saved = w.props.windows?.[0], view = saved && viewFromFile(w, saved)
      const first = view ? w.getSheet(view.sheetId)! : w.sheets.find((s) => !s.props.hidden) ?? w.sheets[0]
      if (view) { const ui = useUi.getState(); ui.set({ places: view.places ?? {}, panes: view.panes, scroll: {} }) }
      set({
        workbook: w,
        activeSheetId: first.id,
        filePath,
        dirty: unsavedBaseline,
        version: get().version + 1,
        layoutVersion: get().layoutVersion + 1,
        lastChange: null,
        sheetSelections: view?.selections ?? {},
        selection: view?.selections[first.id] ?? defaultSel()
      })
    },
    setActiveSheet: (id) => {
      const st = get()
      if (id === st.activeSheetId) return
      const saved = { ...st.sheetSelections, [st.activeSheetId]: st.selection }
      set({ activeSheetId: id, sheetSelections: saved, selection: saved[id] ?? defaultSel() })
    },
    setSelection: (selection) => {
      const prev = get().selection
      if (prev === selection || (prev.active.row === selection.active.row && prev.active.col === selection.active.col &&
        prev.ranges.length === selection.ranges.length && prev.ranges.every((r, i) => {
          const n = selection.ranges[i]
          return r.start.row === n.start.row && r.start.col === n.start.col && r.end.row === n.end.row && r.end.col === n.end.col
        }))) return
      const { workbook, activeSheetId } = get(), sheet = workbook.getSheet(activeSheetId)
      if (sheet && !isSelectable(workbook, sheet, selection.active.row, selection.active.col)) return
      set({ selection })
    },
    follow: ({ filePath, dirty }) => { following = true; set({ filePath, dirty }) },
    markUnsaved: () => {
      unsavedBaseline = true
      set({ dirty: true, version: get().version + 1 })
    },
    markSaved: (filePath, token) => {
      savedToken = token ?? get().workbook.historyToken
      unsavedBaseline = false
      set({ filePath, dirty: get().workbook.historyToken !== savedToken })
    }
  }
})

// Another region: texts that formulas read as numbers and dates, or write, can change (the document itself does not).
// A document that is still loading is calculated with it at the end.
onRegionChange(() => {
  const { workbook } = useDoc.getState(), client = hostClient()
  if (!isAttached()) {
    if (client) client.setRegion(userRegion())
    else if (!isDocumentLoading()) workbook.engine?.recalculate(true)
  }
  useDoc.setState((s) => ({ version: s.version + 1, layoutVersion: s.layoutVersion + 1 }))
})

/** Convenience accessors (non-reactive). */
export function activeSheet() {
  const st = useDoc.getState()
  return st.workbook.getSheet(st.activeSheetId) ?? st.workbook.sheets[0]
}
