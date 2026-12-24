/**
 * Transient UI state (editing, dialogs, menus, clipboard, panels). OWNED BY: UI agent.
 */
import { create } from 'zustand'
import type { CellAddress, RangeAddress } from '@core/model/address'
import type { ClipboardData, SlicerTarget } from '@core/commands'
import type { DeepReadonly } from '@core/model/styles'
import type { Runs } from '@core/model/richText'
import type { FontStyle } from '@core/model/types'
import type { WindowEntry } from '../../../shared/views'
import { nextEdit, type EditSnapshot } from '../editing/editState'
import type { SavedAction } from '@core/actions'
import type { Kept } from '../automate/library'

export interface PointRef {
  /** Span of the inserted reference text in `text`. */
  start: number
  end: number
  anchor: CellAddress
  focus: CellAddress
  sheetId: string
}

export interface EditState {
  sheetId: string
  row: number
  col: number
  text: string
  /** Caret / selection inside text. */
  selStart: number
  selEnd: number
  /** 'enter': arrows commit (or point); 'edit': arrows move caret (F2 / double-click). */
  mode: 'enter' | 'edit'
  /** Which control has focus. */
  source: 'cell' | 'bar'
  point: PointRef | null
  /** Text when editing began (to detect changes). */
  original: string
  /** Formatting inside the text (undefined: none so far). Kept in step with `text` by editing/editState.ts. */
  runs?: Runs
  originalRuns?: Runs
  /** Font for the characters typed next, when it was changed without a selection. */
  typing?: DeepReadonly<FontStyle>
  /** Font of the cell itself. */
  cellFont?: DeepReadonly<FontStyle>
  /** Undo and redo inside the edit. */
  past?: EditSnapshot[]
  future?: EditSnapshot[]
  /** Caret after the last typed letter: the next one there belongs to the same undo step. */
  typedAt?: number
}

export type DialogState =
  | { type: 'formatCells'; tab?: 'number' | 'alignment' | 'font' | 'border' | 'fill' | 'protection' }
  | { type: 'find'; replace: boolean }
  | { type: 'goTo' }
  | { type: 'sort' }
  | { type: 'names' }
  | { type: 'size'; axis: 'row' | 'col' }
  | { type: 'conditional'; preset?: string }
  | { type: 'validation' }
  | { type: 'pasteSpecial' }
  | { type: 'insertFunction'; initial?: string }
  | { type: 'hyperlink' }
  | { type: 'objectLink' }
  | { type: 'control'; sheetId: string; id: string }
  | { type: 'insertSlicers'; target: SlicerTarget & { sheetId: string }; timeline: boolean; field?: string }
  | { type: 'slicerSettings' | 'slicerConnections'; sheetId: string; id: string }
  | { type: 'pivotConnections'; sheetId: string; pivotId: string }
  | { type: 'renameSheet'; sheetId: string }
  | { type: 'tabColor'; sheetId: string }
  | { type: 'unhideSheet' }
  | { type: 'message'; title: string; message: string; buttons?: string[]; onResult?: (button: string) => void }
  /** Asks for an existing password; `submit` throws when it is wrong. `other`: label of the second button. */
  | { type: 'password'; title: string; message?: string; okLabel?: string; other?: string; submit(password: string): Promise<void>; onCancel?: () => void }
  | { type: 'protectSheet' }
  | { type: 'protectWorkbook' }
  | { type: 'editRanges' }
  | { type: 'saveOptions' }
  | { type: 'versionName'; value: string; done(name: string | null): void }
  | { type: 'arrangeWindows' }
  | { type: 'customViews' }
  | { type: 'compareWindows'; windows: WindowEntry[] }
  | { type: 'unhideWindow'; windows: WindowEntry[] }
  | { type: 'encrypt'; encrypted: boolean; submit(password: string): Promise<void> }
  | { type: 'insertCells'; mode: 'insert' | 'delete' }
  | { type: 'chart'; sheetId: string; chartId?: string; page?: 'type' | 'data' }
  | { type: 'moveChart'; sheetId: string; chartId: string }
  | { type: 'chartTemplate'; sheetId: string; chartId: string }
  | { type: 'sparklines'; sparkType: 'line' | 'column' | 'winLoss' }
  | { type: 'pageSetup'; tab?: 'page' | 'margins' | 'headerFooter' | 'sheet' }
  | { type: 'spelling' }
  | { type: 'functionArgs'; name: string; args?: string[]; replace?: { start: number; end: number } }
  | { type: 'goalSeek' }
  | { type: 'dataTable' }
  | { type: 'scenarios' }
  | { type: 'solver' }
  | { type: 'forecastSheet' }
  | { type: 'consolidate' }
  | { type: 'editLinks' }
  | { type: 'queryWeb' }
  | { type: 'queryRange' }
  | { type: 'loadQuery'; id: string }
  | { type: 'queryProperties'; id: string }
  | { type: 'queryText'; id: string }
  | { type: 'dataAnalysis' }
  | { type: 'createTable'; styleName?: string }
  | { type: 'resizeTable'; tableId: string }
  | { type: 'removeDuplicates' }
  | { type: 'group'; ungroup: boolean }
  | { type: 'outlineSettings' }
  | { type: 'subtotal' }
  | { type: 'errorChecking' }
  | { type: 'evaluateFormula' }
  | { type: 'goToSpecial' }
  | { type: 'defineName'; edit?: { name: string; scopeSheetId?: string } }
  | { type: 'createNames' }
  | { type: 'pasteName' }
  | { type: 'advancedFilter' }
  | { type: 'cellStyle'; mode: 'new' | 'modify' | 'duplicate'; name?: string }
  | { type: 'mergeStyles' }
  | { type: 'themeColors' }
  | { type: 'themeFonts' }
  | { type: 'actionRun'; kept: Kept }
  | { type: 'actionProgress' }
  /** `saved`: it is kept there already. `cannot`: what the recorder could not keep. */
  | { type: 'actionEditor'; draft: Omit<SavedAction, 'id'> & { id?: string }; place: 'workbook' | 'app'; saved?: boolean; cannot?: string[] }
  | { type: 'actionList' }
  | { type: 'assignAction'; sheetId: string; id: string }
  | { type: 'pivotCreate'; pivotId?: string; chart?: boolean }
  | { type: 'pivotValueField'; sheetId: string; pivotId: string; index: number; showAs?: string }
  | { type: 'pivot'; what: 'options' | 'field' | 'group' | 'calcField' | 'calcItem' | 'labelFilter' | 'valueFilter' | 'top10' | 'move' | 'pages'; sheetId: string; pivotId: string; field?: string }

export type MenuKind = 'cell' | 'rowHeader' | 'colHeader' | 'sheetTab' | 'custom'

export interface MenuItem {
  label?: string
  command?: string
  arg?: unknown
  shortcut?: string
  disabled?: boolean
  checked?: boolean
  separator?: boolean
  submenu?: MenuItem[]
  action?: () => void
}

export interface MenuState {
  x: number
  y: number
  items: MenuItem[]
  /** The button that opened it (ribbon dropdowns): clicking it again closes the menu. */
  anchor?: HTMLElement
}

export interface ClipState {
  data: ClipboardData
  cut: boolean
  sheetId: string
  range: RangeAddress
  /** Every copied block (Ctrl+click), for the marquee. */
  ranges?: RangeAddress[]
  /** The text we placed on the system clipboard (to recognise our own copy on paste). */
  text: string
}

export interface FilterMenuState {
  sheetId: string
  /** The table whose filter it is; absent for the sheet's own AutoFilter. */
  tableId?: string
  col: number
  x: number
  y: number
}

/** Pages of the File tab (backstage). */
export type BackstagePage = 'info' | 'new' | 'open' | 'history' | 'export' | 'print' | 'options'

export interface UiState {
  /** File tab (backstage) page, or null when the workbook is showing. */
  backstage: BackstagePage | null
  editing: EditState | null
  dialog: DialogState | null
  menu: MenuState | null
  filterMenu: FilterMenuState | null
  clip: ClipState | null
  showClaude: boolean
  claudeWidth: number
  showFormulaBar: boolean
  formulaBarExpanded: boolean
  showFormulas: boolean
  ribbonTab: 'home' | 'insert' | 'pageLayout' | 'formulas' | 'data' | 'review' | 'view' | 'automate' | 'chartDesign' | 'chartFormat' | 'pictureFormat' | 'shapeFormat' | 'sparkline' | 'slicer' | 'timeline' | 'pivotAnalyze' | 'pivotDesign' | 'tableDesign'
  /** Thin page-break lines in Normal view, once a break was inserted there (session only, like Excel's option). */
  showPageBreaks: boolean
  ribbonCollapsed: boolean
  /** Format painter: style snapshot to apply on next selection. */
  painter: { styles: number[][]; sticky: boolean } | null
  /** Per-sheet scroll offsets; x2, y2: of the right and lower panes of a split window. */
  scroll: Record<string, { x: number; y: number; x2?: number; y2?: number }>
  /** First cells of the panes of sheets not shown yet, as the file has them; `scroll` goes before (windows/fileWindows.ts). */
  places: Record<string, { top?: CellAddress; corner?: CellAddress }>
  /** The pane of a split sheet used last (grid/panes.ts). */
  panes: Record<string, 'tl' | 'tr' | 'bl' | 'br'>
  status: string | null
  /** Message bar above the grid: about the open document, dismissed by the user. */
  notice: { text: string; details?: string } | null
  calculating: boolean
  /** Fill-handle drag result options ("Auto Fill Options"). */
  lastFill: { sheetId: string; source: RangeAddress; target: RangeAddress } | null
  /** The paste its options button belongs to; `external`: data from another program. */
  lastPaste: { sheetId: string; dest: RangeAddress; target: RangeAddress; external?: { text: string; html: string } } | null
  set(patch: Partial<UiState>): void
  setEditing(e: EditState | null): void
  patchEditing(p: Partial<EditState>): void
  openDialog(d: DialogState): void
  closeDialog(): void
  showMessage(title: string, message: string, buttons?: string[]): Promise<string>
}

export const useUi = create<UiState>((set, get) => ({
  backstage: null,
  editing: null,
  dialog: null,
  menu: null,
  filterMenu: null,
  clip: null,
  showClaude: false,
  claudeWidth: 380,
  showFormulaBar: true,
  formulaBarExpanded: false,
  showFormulas: false,
  ribbonTab: 'home',
  ribbonCollapsed: false,
  painter: null,
  scroll: {},
  places: {},
  panes: {},
  status: null,
  notice: null,
  calculating: false,
  lastFill: null,
  lastPaste: null,
  showPageBreaks: false,
  set: (patch) => set(patch),
  setEditing: (editing) => set({ editing }),
  patchEditing: (p) => {
    const e = get().editing
    if (e) set({ editing: nextEdit(e, p) })
  },
  openDialog: (dialog) => set({ dialog, menu: null }),
  closeDialog: () => set({ dialog: null }),
  showMessage: (title, message, buttons = ['OK']) =>
    new Promise<string>((resolve) => set({ dialog: { type: 'message', title, message, buttons, onResult: resolve } }))
}))

export const isMac = (): boolean => {
  const w = globalThis as unknown as { api?: { platform?: string }; navigator?: { platform?: string } }
  return w.api?.platform === 'darwin' || (!w.api && /Mac/i.test(w.navigator?.platform ?? ''))
}

/** Primary modifier: Cmd on macOS, Ctrl elsewhere. */
export const modKey = (e: { metaKey: boolean; ctrlKey: boolean }): boolean => (isMac() ? e.metaKey : e.ctrlKey)

/** Human label for a shortcut, e.g. "Ctrl+B" / "⌘B". */
export function shortcutLabel(s: string): string {
  if (!isMac()) return s.replace(/Mod/g, 'Ctrl')
  return s.replace(/Mod\+/g, '⌘').replace(/Shift\+/g, '⇧').replace(/Alt\+/g, '⌥').replace(/Ctrl\+/g, '⌃')
}
