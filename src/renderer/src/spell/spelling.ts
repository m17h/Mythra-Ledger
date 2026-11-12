/**
 * Review › Spelling (F7): walks the sheet's text constants like Excel's Spelling dialog. Starts at
 * the active cell, goes row by row, wraps to the top, and stops when it gets back to where it
 * started. With a multi-cell selection only the selection is checked. The checker itself is the
 * window's Chromium spellchecker (macOS: the system one), reached through window.api.spell.
 */
import type { Sheet } from '@core/model/sheet'
import { keyToAddress, type CellAddress, type RangeAddress } from '@core/model/address'

/** Returns the misspelled words among `words` with their suggestions. */
export interface Checker {
  check(words: string[]): Promise<Record<string, string[]>>
}

export interface SpellOptions { ignoreUppercase: boolean; ignoreNumbers: boolean; ignoreInternet: boolean }

export interface Token { word: string; start: number; end: number }
export interface Issue extends Token { row: number; col: number; text: string; suggestions: string[] }

const WORD = /[\p{L}\p{M}]+(?:['’][\p{L}\p{M}]+)*/gu
const INTERNET = /^(?:[a-z][a-z0-9+.-]*:\/\/|www\.|mailto:)|^[^\s@]+@[^\s@]+\.[^\s@]+$|^(?:[a-z]:)?[\\/]/i

/** Words worth checking in `text` (skipping URLs, e-mail addresses, words with digits, ALL CAPS). */
export function tokens(text: string, opts: SpellOptions): Token[] {
  const out: Token[] = []
  for (const m of text.matchAll(WORD)) {
    const start = m.index!, end = start + m[0].length
    const word = m[0]
    // The whitespace-delimited chunk around the word decides "contains numbers" / "internet address".
    let a = start, b = end
    while (a > 0 && !/\s/.test(text[a - 1])) a--
    while (b < text.length && !/\s/.test(text[b])) b++
    const chunk = text.slice(a, b).replace(/^[("'“‘[]+|[)"'”’\].,;:!?]+$/g, '')
    if (opts.ignoreInternet && INTERNET.test(chunk)) continue
    // Excel's "words" are whitespace-delimited: "Q3", "2nd" and "5-day" all contain numbers.
    if (opts.ignoreNumbers && /\d/.test(chunk)) continue
    if (opts.ignoreUppercase && word.length > 1 && word === word.toUpperCase() && word !== word.toLowerCase()) continue
    out.push({ word, start, end })
  }
  return out
}

/** Text cells to check, in Excel's order (row by row from `from`, wrapping). */
export function spellCells(sheet: Sheet, from: CellAddress, within: RangeAddress | null): CellAddress[] {
  const cells: CellAddress[] = []
  for (const [key, cell] of sheet.cells) {
    if (cell.formula !== undefined || typeof cell.value !== 'string' || !cell.value.trim()) continue
    const a = keyToAddress(key)
    if (within && (a.row < within.start.row || a.row > within.end.row || a.col < within.start.col || a.col > within.end.col)) continue
    if (sheet.hiddenRows.has(a.row) || sheet.hiddenCols.has(a.col)) continue
    cells.push(a)
  }
  cells.sort((x, y) => x.row - y.row || x.col - y.col)
  const i = cells.findIndex((c) => c.row > from.row || (c.row === from.row && c.col >= from.col))
  return i <= 0 ? cells : [...cells.slice(i), ...cells.slice(0, i)]
}

/** At most this many words per spell-check request (the main-process checker accepts up to 500). */
export const MAX_BATCH = 200
/** Look ahead this many cells when batching words into one request. */
const LOOKAHEAD_CELLS = 400

export interface SessionOptions {
  /** Cells the user may not change (locked cells on a protected sheet) are skipped. */
  isLocked?: (a: CellAddress) => boolean
  /** Cell text source (DocumentHost: a snapshot of the whole sheet's text cells). */
  textAt?: (a: CellAddress) => string | null
}

/** Iterates misspellings; Ignore/Change state lives here for one run of the dialog. */
export class SpellSession {
  private index = 0
  private offset = 0
  private cancelled = false
  readonly ignoreAll: Set<string>
  readonly changeAll = new Map<string, string>()
  /** Checked words: suggestions when misspelled, null when correct. Unchecked words are absent. */
  private known = new Map<string, string[] | null>()
  /** Locked cells skipped so far (reported when the check completes). */
  skippedLocked = 0
  constructor(private sheet: Sheet, private cells: CellAddress[], private checker: Checker, private opts: SpellOptions, ignoreAll?: Set<string>, private options: SessionOptions = {}) {
    this.ignoreAll = ignoreAll ?? new Set()
  }
  get progress(): { index: number; total: number } { return { index: this.index, total: this.cells.length } }
  /** Supply the cell list later (DocumentHost: it comes from the whole sheet, asynchronously). */
  setCells(cells: CellAddress[]): void { this.cells = cells; this.index = 0; this.offset = 0 }

  /** Stop the scan; a pending next() resolves null. */
  cancel(): void { this.cancelled = true }
  get isCancelled(): boolean { return this.cancelled }

  /** Options changed while running: they apply from the current word on. */
  setOptions(opts: SpellOptions): void { this.opts = { ...opts } }
  /** Re-examine the current cell from this issue's word (after an option change). */
  rewind(issue: Issue): void { this.offset = issue.start }

  private textAt(a: CellAddress): string | null {
    if (this.options.textAt) return this.options.textAt(a)
    const v = this.sheet.getCell(a.row, a.col)?.value
    return typeof v === 'string' ? v : null
  }

  /** Check the words of upcoming cells in a few batched requests (not one per cell). */
  private async prefetch(): Promise<void> {
    const words: string[] = []
    const seen = new Set<string>()
    for (let i = this.index; i < this.cells.length && i < this.index + LOOKAHEAD_CELLS && words.length < MAX_BATCH * 3; i++) {
      const text = this.textAt(this.cells[i])
      if (text === null) continue
      for (const t of tokens(text, this.opts)) if (!this.known.has(t.word) && !seen.has(t.word)) { seen.add(t.word); words.push(t.word) }
    }
    for (let i = 0; i < words.length && !this.cancelled; i += MAX_BATCH) {
      const batch = words.slice(i, i + MAX_BATCH)
      const bad = await this.checker.check(batch)
      for (const w of batch) this.known.set(w, bad[w] ?? null)
    }
  }

  /**
   * Next issue at or after the cursor. `apply` writes text for Change All words found along the way.
   * Resolves null when done or cancelled.
   */
  async next(apply: (a: CellAddress, text: string) => void): Promise<Issue | null> {
    let scanned = 0
    while (this.index < this.cells.length) {
      if (this.cancelled) return null
      const a = this.cells[this.index]
      let text = this.textAt(a)
      if (text === null) { this.index++; this.offset = 0; continue }
      if (this.offset === 0 && this.options.isLocked?.(a)) { this.skippedLocked++; this.index++; continue }
      const found = tokens(text, this.opts)
      if (found.some((t) => t.start >= this.offset && !this.known.has(t.word))) {
        await this.prefetch()
        if (this.cancelled) return null
      }
      let issue: Issue | null = null, rescan = false
      for (const t of found) {
        if (t.start < this.offset) continue
        const key = t.word.toLocaleLowerCase()
        if (this.ignoreAll.has(key)) continue
        const auto = this.changeAll.get(key)
        if (auto !== undefined) {
          text = text.slice(0, t.start) + auto + text.slice(t.end)
          apply(a, text)
          this.offset = t.start + auto.length
          rescan = true
          break
        }
        const suggestions = this.known.get(t.word)
        if (suggestions === undefined) { rescan = true; break } // not checked yet (cancelled batch): check again
        if (!suggestions) continue
        this.offset = t.start
        issue = { ...t, row: a.row, col: a.col, text, suggestions: suggestions.slice(0, 8) }
        break
      }
      if (issue) return issue
      if (rescan) continue
      this.index++
      this.offset = 0
      // Keep the window responsive on very large sheets.
      if (++scanned % 500 === 0) await new Promise((r) => setTimeout(r, 0))
    }
    return null
  }
  /** Ignore Once: move past the current word. */
  skip(issue: Issue): void { this.offset = issue.end }
  ignore(issue: Issue): void { this.ignoreAll.add(issue.word.toLocaleLowerCase()); this.offset = issue.end }
  /** Change (and optionally Change All): returns the new cell text to write. */
  change(issue: Issue, replacement: string, all = false): string {
    if (all) this.changeAll.set(issue.word.toLocaleLowerCase(), replacement)
    this.offset = issue.start + replacement.length
    return issue.text.slice(0, issue.start) + replacement + issue.text.slice(issue.end)
  }
}

/** Words added with Ignore All persist for the app session (like Excel). */
export const sessionIgnored = new Set<string>()
