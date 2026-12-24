/** Several windows on one workbook, and how windows are placed: what main and the pages tell each other. */

/** The document as the title of every one of its windows shows it. */
export interface DocumentInfo { path: string | null; title?: string; dirty: boolean; readOnly?: boolean }
export interface WindowsInfo {
  /** Place of this window among those of its workbook (from 1), and how many there are. */
  index: number
  count: number
  /** Side by side with another window; `sync`: they scroll together. */
  pair: { sync: boolean } | null
  doc?: DocumentInfo
  /** Windows hidden with View > Hide, of all workbooks. */
  hidden: number
}
export interface WindowEntry { id: number; title: string; current: boolean; sameWorkbook: boolean; hidden: boolean }
/** Where a window stands on the screen. */
export interface WindowBounds { x: number; y: number; width: number; height: number }
/** A window of a file that is opened; the first one is the window that opens it. `state`: what it shows. */
export interface SavedWindow { state?: unknown; bounds?: WindowBounds; hidden?: boolean }
/** A window as the file is to have it; `state`: what it says about itself, null when it does not answer. The one with the document comes first. */
export interface OpenWindow { state: unknown; bounds: WindowBounds; hidden: boolean }
export const ARRANGEMENTS = ['tiled', 'horizontal', 'vertical', 'cascade'] as const
export type Arrangement = (typeof ARRANGEMENTS)[number]
/** A command an attached window passes to the first one. `context`: where it was given. */
export interface PassedCommand { command: string; arg?: unknown; context?: { sheetId: string; selection: unknown } }
/** A formula written in one window waits for a reference; `at`: the cells pointed at last. */
export interface Pointing { at: { sheetId: string; start: { row: number; col: number }; end: { row: number; col: number } } | null }
/** A cell pressed in another window for it. `extend`: with what was pressed before; `done`: the button was let go. */
export interface PointedCell { sheetId: string; row: number; col: number; extend: boolean; done: boolean }
/** Questions main asks a window: finish what is being typed; and also say how the document is shown; or (`place`) only say it, for the file; or show it that way. */
export type WindowQuestion = { id: string; what: 'commit' | 'state' | 'place' } | { id: string; what: 'take'; state: unknown }
export interface WindowAnswer { ok: boolean; state?: unknown }
