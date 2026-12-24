/**
 * DocumentHost wire protocol (UI thread <-> document worker). See docs/PERFORMANCE_PLAN.md,
 * "DocumentHost". Everything here is structured-clone safe; typed arrays in tiles and save
 * requests are transferred.
 */
import type { CellAddress, RangeAddress } from '@core/model/address'
import type { CellStyle, Comment, DefinedName, Hyperlink, SheetProps, StructuralChange, WorkbookProps } from '@core/model/types'
import type { WorkbookLink } from '@core/links'
import type { ChangeOrigin, Workbook } from '@core/model/workbook'
import type { CfResult } from '../grid/cf'
import type { Region } from '@core/locale/region'

export const TILE_ROWS = 64
export const TILE_COLS = 32
export const TILE_CELLS = TILE_ROWS * TILE_COLS

/** Cell tags inside a tile. */
export const TT_NULL = 0 // style-only cell
export const TT_NUM = 1
export const TT_STR = 2 // nums[i] = index into strs
export const TT_TRUE = 3
export const TT_FALSE = 4
export const TT_ERR = 5 // nums[i] = index into strs (error code)

/** Inclusive tile-coordinate rectangle. */
export interface TileRect { tr0: number; tr1: number; tc0: number; tc1: number }

export const inRects = (rects: TileRect[], tr: number, tc: number): boolean => rects.some((r) => tr >= r.tr0 && tr <= r.tr1 && tc >= r.tc0 && tc <= r.tc1)

export const tileKey = (sheetId: string, tr: number, tc: number): string => `${sheetId}|${tr}|${tc}`

export interface Tile {
  sheetId: string
  tr: number
  tc: number
  /** Host revision the tile was encoded at. */
  rev: number
  /** Present cells: position inside the tile, (row - tr*64) * 32 + (col - tc*32). */
  idx: Uint16Array
  tags: Uint8Array
  nums: Float64Array
  /** Cell-level style ids (host ids; the replica mirrors the table with identical ids). */
  styles: Int32Array
  strs: string[]
  formulas?: [number, string][]
  arrays?: [number, RangeAddress][]
  spills?: [number, CellAddress][]
  cf?: [number, CfResult][]
  /** Sparklines in the tile: values and the group's shared axis range (when the group uses one). */
  spark?: [number, { v: (number | null)[]; gr: { min: number; max: number } | null }][]
}

export interface HistoryState {
  canUndo: boolean
  canRedo: boolean
  undoLabel?: string
  redoLabel?: string
  /** Numbered historyToken (stable for a given undo/redo position). */
  token: number
}

export interface SheetMeta {
  id: string
  /** Present when the sheet props changed. */
  props?: SheetProps
  used: RangeAddress | null
  cellCount: number
  /** Present when line data was (re)sent: logical index -> value, as typed arrays (transferred). */
  lines?: {
    rowHeights: LinePairs
    colWidths: LinePairs
    rowStyles: LinePairs
    colStyles: LinePairs
    hiddenRows: Int32Array
    hiddenCols: Int32Array
  }
  /** Line data not sent yet (big documents): the UI asks for it when it shows the sheet. */
  linesPending?: boolean
  /** Present when annotations were (re)sent: logical cell key -> value. */
  notes?: { comments: [number, Comment][]; links: [number, Hyperlink][] }
  /** Annotation changes at the cells a commit touched (null: removed). */
  notesDelta?: { comments: [number, Comment | null][]; links: [number, Hyperlink | null][] }
}

export interface LinePairs { idx: Int32Array; v: Float64Array }

/** Transferable buffers of a metadata delta (line data). */
export function metaTransfers(meta: MetaDelta, out: Transferable[] = []): Transferable[] {
  for (const m of meta.sheets ?? []) {
    const l = m.lines
    if (!l) continue
    for (const p of [l.rowHeights, l.colWidths, l.rowStyles, l.colStyles]) out.push(p.idx.buffer as ArrayBuffer, p.v.buffer as ArrayBuffer)
    out.push(l.hiddenRows.buffer as ArrayBuffer, l.hiddenCols.buffer as ArrayBuffer)
  }
  return out
}

export interface MetaDelta {
  /** Full sheet id order when the sheet list changed. */
  order?: string[]
  sheets?: SheetMeta[]
  styles?: { from: number; list: CellStyle[]; explicit: number[] }
  names?: DefinedName[]
  props?: WorkbookProps
  /** Links to other workbooks, without the values read from them. */
  links?: { list: WorkbookLink[]; folder?: string }
  history: HistoryState
  calcMode?: string
}

/** One recorded command call: `[module, name, ...args]` (Sheet arguments travel as {__sheet: id}). */
export type RecordedCall = [string, string, ...unknown[]]

export interface DocContext {
  sheetId: string
  selection: { active: CellAddress; ranges: RangeAddress[] }
}

export type HostRequest =
  | { type: 'load'; epoch: number; kind: 'new' | 'xlsx' | 'csv'; bytes?: Uint8Array; name?: string; delimiter?: string; sheetName?: string; sheetId?: string; journal?: string }
  /** Stop the open in progress; the previous document comes back. */
  | { type: 'cancelLoad' }
  /** AutoRecover journaling on the host's change sets (journal.ts records, text only to the UI). */
  | { type: 'journal'; action: 'enable' | 'disable' | 'reset' }
  | { type: 'viewport'; epoch: number; sheetId: string; rects: TileRect[] }
  | { type: 'tiles'; epoch: number; sheetId: string; keys: [number, number][]; evict?: string[] }
  | ({ type: 'batch'; epoch: number; cmdId: number; label: string; origin: ChangeOrigin; history: 'normal' | 'none'; calls: RecordedCall[] } & DocContext)
  | ({ type: 'op'; epoch: number; cmdId: number; name: string; arg?: unknown } & DocContext)
  | { type: 'undo' | 'redo'; epoch: number; cmdId: number }
  | ({ type: 'query'; epoch: number; name: string; arg?: unknown } & DocContext)
  | ({
      type: 'tool'; epoch: number; cmdId: number; tool: string; args: unknown; dirty: boolean
      /** Claude request id, its deadline (epoch ms), and its slot in the shared cancel flags. */
      requestId?: string; deadline?: number; cancelSlot?: number
    } & DocContext)
  /** Shared cancel flags (Int32Array over a SharedArrayBuffer): set by the UI, read just before a tool runs. */
  | { type: 'cancelFlags'; flags: Int32Array }
  | { type: 'save'; epoch: number; journalReset?: boolean; format?: 'xlsx' | 'xlsm' }
  /** The io-host port, handed to the host (null: drop it). */
  | { type: 'ioPort'; port: MessagePort | null }
  /** Snapshot and send it over the io-host port with a main-issued destination token. */
  | { type: 'saveToIo'; epoch: number; token: string; journalReset?: boolean; format?: 'xlsx' | 'xlsm' }
  | { type: 'saveDone'; epoch: number; jobId: number; commit: boolean; invalidate?: boolean }
  | { type: 'recoverySnapshot'; epoch: number; mode: 'full' }
  | { type: 'ping' }
  /** The user's region changed (or differs from the US form at the start): texts are read and written that way. */
  | { type: 'region'; region: Region }
  /** Another window on the document: it talks to a core of its own over this port (host/views.ts). */
  | { type: 'openView'; id: number; port: MessagePort }
  | { type: 'closeView'; id: number }
  /** First request of such a window: the document as it is now comes as a reset. */
  | { type: 'attach' }
  /** In-process hosts only (tests): take ownership of an existing Workbook object. */
  | { type: 'adopt'; epoch: number; wb: Workbook }
  /** Run one hostable function and return its (serialized) result; read calls never mutate. */
  | ({ type: 'call'; epoch: number; cmdId: number; mod: string; name: string; args: unknown[]; read: boolean } & DocContext)

/** A ChangeSet without its heavy parts (cell keys are capped; structural ids dropped). */
export interface ChangeLite {
  cells: [string, number[]][]
  /** More cells changed than were listed. */
  truncated?: boolean
  layout: string[]
  sheetProps: string[]
  sheetList: boolean
  names: boolean
  links?: boolean
  structural: StructuralChange[]
}

export const CHANGE_KEYS_CAP = 20_000

export interface HostReply {
  epoch: number
  revision: number
  value?: unknown
  /** New selection / active sheet requested by the op (Claude select_range, insert sheet, …). */
  selection?: DocContext['selection']
  activeSheetId?: string
  message?: string
}

export type HostPush =
  | { push: 'reset'; epoch: number; revision: number; meta: MetaDelta; order: string[]; replaced?: boolean; filePath?: string | null; tiles?: Tile[] }
  | { push: 'commit'; epoch: number; revision: number; cmdId?: number; origin: ChangeOrigin; label?: string; structural: string[]; change?: ChangeLite; meta: MetaDelta; tiles: Tile[]; stale: string[]; rolledBack?: boolean; trial?: boolean; journal?: string | null; journalGen?: number }
  | { push: 'progress'; epoch: number; loaded: number; total: number; name: string | null }
  | { push: 'tiles'; epoch: number; revision: number; tiles: Tile[] }
  | { push: 'status'; epoch: number; text: string | null }
  /** Cells wait for these answers from the web (core/online). */
  | { push: 'wants'; epoch: number; keys: string[] }

export function isHostPush(data: unknown): data is HostPush {
  return !!data && typeof data === 'object' && typeof (data as { push?: unknown }).push === 'string'
}

/** Transferable buffers of a tile list. */
export function tileTransfers(tiles: Tile[], out: Transferable[] = []): Transferable[] {
  for (const t of tiles) out.push(t.idx.buffer as ArrayBuffer, t.tags.buffer as ArrayBuffer, t.nums.buffer as ArrayBuffer, t.styles.buffer as ArrayBuffer)
  return out
}
