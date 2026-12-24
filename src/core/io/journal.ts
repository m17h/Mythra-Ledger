/**
 * AutoRecover operation journal (pure TS).
 *
 * Records are STATE-based: per committed transaction, the resulting user data of every cell it
 * touched (value, formula, array range, style, note, link). Replaying records in order onto the
 * base the journal started from therefore reproduces the document exactly — including undo/redo,
 * which commit ordinary change sets. Styles are written once (by content) and mapped back to ids on
 * replay. Sheets are addressed by name.
 *
 * Only cell-level changes are journaled. Structural edits (insert/delete rows, sheet list, names,
 * sheet properties, sizes) make `journalRecords` return null: the caller then takes a fresh
 * recovery snapshot and restarts the journal from it (that is also the compaction step). So do
 * change sets touching more than JOURNAL_MAX_CELLS cells (a sort or fill over a big table): the
 * incremental snapshot is cheaper than encoding them, and it keeps every batch far below
 * JOURNAL_MAX_BATCH_CHARS, the cap main enforces. The wire format is documented in
 * docs/PERFORMANCE_PLAN.md ("AutoRecover journal format").
 */
import type { Workbook, ChangeSet } from '../model/workbook'
import type { CellStyle, CellValue, Comment, Hyperlink } from '../model/types'
import type { RangeAddress } from '../model/address'

export type JournalRecord =
  /** Style definition; `d: 1` = the explicit-default (Normal on the cell) sentinel. */
  | { t: 's'; i: number; v: CellStyle; d?: 1 }
  | { t: 'c'; s: string; k: number; v?: CellValue; f?: string; a?: RangeAddress; y?: number; n?: Comment; l?: Hyperlink; x?: 1 }

/** A change set touching more cells than this is not journaled (snapshot instead). */
export const JOURNAL_MAX_CELLS = 50_000
/**
 * Longest batch (string length) main accepts in one recovery:journal call. Producers buffer at most
 * JOURNAL_BUFFER_CHARS before switching to a snapshot, so a valid producer never gets near it.
 */
export const JOURNAL_MAX_BATCH_CHARS = 64 * 1024 * 1024
/** Pending (unsent) journal text after which the producer takes a snapshot instead. */
export const JOURNAL_BUFFER_CHARS = 8 * 1024 * 1024

/** Writer-side state: which style ids the journal has already defined. */
export class JournalStyles {
  readonly written = new Set<number>([0])
}

/** Records for one change set, or null when it cannot be journaled (take a snapshot instead). */
export function journalRecords(wb: Workbook, cs: ChangeSet, styles: JournalStyles): JournalRecord[] | null {
  if (cs.rolledBack || cs.trial) return []
  if (cs.structural.length || cs.sheetList || cs.names || cs.sheetProps.size || cs.layout.size) return null
  let touched = 0
  for (const keys of cs.cells.values()) if ((touched += keys.size) > JOURNAL_MAX_CELLS) return null
  const out: JournalRecord[] = []
  for (const [sheetId, keys] of cs.cells) {
    const sheet = wb.getSheet(sheetId)
    if (!sheet) return null
    for (const k of keys) {
      const c = sheet.cells.get(k)
      const note = sheet.comments.get(k), link = sheet.hyperlinks.get(k)
      const r: JournalRecord = { t: 'c', s: sheet.name, k }
      if (c) {
        r.v = c.value
        if (c.formula !== undefined) r.f = c.formula
        if (c.arrayRange) r.a = c.arrayRange
        if (c.styleId) {
          if (!styles.written.has(c.styleId)) { styles.written.add(c.styleId); out.push({ t: 's', i: c.styleId, v: wb.styles.get(c.styleId), ...(wb.styles.isExplicitDefault(c.styleId) ? { d: 1 as const } : {}) }) }
          r.y = c.styleId
        }
      } else r.x = 1
      if (note) r.n = note
      if (link) r.l = link
      out.push(r)
    }
  }
  return out
}

/** Serialise records as JSON lines (one line per record). */
export const encodeRecords = (records: JournalRecord[]): string => records.map(r => JSON.stringify(r)).join('\n') + (records.length ? '\n' : '')

/** Parse journal text; a torn final line (crash mid-append) is ignored. */
export function decodeJournal(text: string): JournalRecord[] {
  const out: JournalRecord[] = []
  for (const line of text.split('\n')) {
    if (!line) continue
    try { out.push(JSON.parse(line) as JournalRecord) } catch { break }
  }
  return out
}

/** Replay records onto a workbook freshly loaded from the journal's base (no history kept). */
export function applyJournal(wb: Workbook, records: JournalRecord[]): void {
  const styleMap = new Map<number, number>([[0, 0]])
  wb.withoutHistory(() => {
    for (const r of records) {
      if (r.t === 's') { styleMap.set(r.i, r.d ? wb.styles.explicitDefault() : wb.styles.intern(r.v)); continue }
      const sheet = wb.getSheetByName(r.s)
      if (!sheet) continue
      const row = Math.floor(r.k / 16384), col = r.k % 16384
      wb.setCell(sheet.id, row, col, r.x ? undefined : { value: r.v ?? null, formula: r.f, arrayRange: r.a, styleId: r.y ? styleMap.get(r.y) : undefined })
      wb.setComment(sheet.id, row, col, r.n)
      wb.setHyperlink(sheet.id, row, col, r.l)
    }
  })
}
