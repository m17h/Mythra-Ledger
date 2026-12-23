/**
 * Replays Workbook.structuralLog over references in preserved content: after inserting a row or
 * renaming a sheet, `Sheet1!$A$5` in a slicer cache or a trendline has to say what Excel would have
 * made of it. References go through the same functions as cell formulas, so both always agree.
 */
import { formatAddress, formatRange, parseRange, type RangeAddress } from '../../model/address'
import type { StructuralLogEntry } from '../../model/structuralLog'
import type { StructuralChange } from '../../model/types'
import type { Workbook } from '../../model/workbook'
import { adjustFormulaText } from '../../engine/adjust'
import { adjustRangeForBand, shiftIndex } from '../../commands'
import { shiftRange, type CellShift } from '../../commands/shiftCells'

interface Step {
  change: StructuralChange
  /** Sheet that unqualified references are on, at this step. */
  sheet: string
  /** The sheet list as it was (all that formula adjustment looks at). */
  book: Workbook
}

const bandOf = (c: StructuralChange): { axis: 'row' | 'col'; at: number; count: number; insert: boolean } | null =>
  c.kind === 'insertRows' || c.kind === 'deleteRows' || c.kind === 'insertCols' || c.kind === 'deleteCols'
    ? { axis: c.kind.endsWith('Rows') ? 'row' : 'col', at: c.at, count: c.count, insert: c.kind.startsWith('insert') }
    : null

export class Adjuster {
  constructor(private steps: Step[]) {}

  /** Nothing happened that could move a reference. */
  get idle(): boolean {
    return !this.steps.length
  }

  formula(f: string): string {
    if (!f) return f
    for (const s of this.steps) f = adjustFormulaText(f, s.sheet, s.change, s.book)
    return f
  }

  /** A reference on this sheet; null when its cells were deleted or moved to another sheet. */
  area(r: RangeAddress): RangeAddress | null {
    let cur: RangeAddress | null = r
    for (const s of this.steps) {
      if (!cur) return null
      const c = s.change
      const band = bandOf(c)
      if (band) { if (c.kind !== 'moveRange' && 'sheetId' in c && c.sheetId === s.sheet) cur = adjustRangeForBand(cur, band.axis, band.at, band.count, band.insert) }
      else if (c.kind === 'shiftCells') cur = c.sheetId === s.sheet && onLines(cur, c) ? adjustRangeForBand(cur, c.axis, c.at, c.count, c.insert) : cur
      else if (c.kind === 'moveRange' && c.sheetId === s.sheet && inside(cur, c.from)) {
        cur = c.toSheetId === s.sheet ? shifted(cur, c.dRow, c.dCol) : null
      }
    }
    return cur
  }

  ref(text: string): string | null {
    if (this.idle) return text
    const r = parseRange(text)
    if (!r) return text
    const next = this.area(r)
    if (!next) return null
    if (sameArea(next, r)) return text
    return !text.includes(':') || (next.start.row === next.end.row && next.start.col === next.end.col) ? formatAddress(next.start) : formatRange(next)
  }

  /** Space-separated list of references; null when nothing is left. */
  sqref(text: string): string | null {
    if (this.idle) return text
    if (!this.steps.some((s) => s.change.kind === 'shiftCells')) return text.trim().split(/\s+/).map((r) => this.ref(r)).filter((r): r is string => r !== null).join(' ') || null
    // Cells inserted beside a range that reaches further split it, one step at a time.
    let list = text.trim().split(/\s+/)
    for (const s of this.steps) {
      const c = s.change, one = new Adjuster([s])
      list = list.flatMap((t) => {
        const r = c.kind === 'shiftCells' && c.sheetId === s.sheet ? parseRange(t) : null
        if (!r) return one.ref(t) ?? []
        return shiftRange(r, c as CellShift).map((x) => (sameArea(x, r) ? t : x.start.row === x.end.row && x.start.col === x.end.col ? formatAddress(x.start) : formatRange(x)))
      })
    }
    return list.join(' ') || null
  }

  /** Row / column of a drawing anchor: the same rule as for our own charts and pictures. */
  line(axis: 'row' | 'col', i: number, end: boolean): number {
    for (const s of this.steps) {
      const band = bandOf(s.change)
      if (!band || band.axis !== axis || (s.change as { sheetId: string }).sheetId !== s.sheet) continue
      const next = shiftIndex(i, band.at, band.count, band.insert)
      i = next ?? (end ? Math.max(0, band.at - 1) : band.at)
    }
    return i
  }

  /**
   * An area that only exists as a whole (a PivotTable report): 'gone' when all of it was deleted or
   * moved to another sheet, 'broken' when an edit went through the middle of it.
   */
  block(text: string): string | 'gone' | 'broken' {
    let cur = parseRange(text)
    if (!cur) return text
    for (const s of this.steps) {
      const c = s.change
      if (!('sheetId' in c) || c.sheetId !== s.sheet) continue
      const band = bandOf(c)
      if (band) {
        const a = cur.start[band.axis], b = cur.end[band.axis]
        const last = band.at + band.count - 1
        if (band.insert ? band.at > a && band.at <= b : band.at <= b && last >= a) return !band.insert && band.at <= a && last >= b ? 'gone' : 'broken'
        const next = adjustRangeForBand(cur, band.axis, band.at, band.count, band.insert)
        if (!next) return 'gone'
        cur = next
      } else if (c.kind === 'shiftCells') {
        const x = c.axis === 'row' ? 'col' : 'row'
        if (cur.end[x] < c.from || cur.start[x] > c.to || cur.end[c.axis] < c.at) continue
        if (!onLines(cur, c) || cur.start[c.axis] < c.at) return 'broken'
        const next = adjustRangeForBand(cur, c.axis, c.at, c.count, c.insert)
        if (!next) return 'gone'
        if (!c.insert && cur.start[c.axis] < c.at + c.count) return 'broken'
        cur = next
      } else if (c.kind === 'moveRange' && overlaps(cur, c.from)) {
        if (!inside(cur, c.from)) return 'broken'
        if (c.toSheetId !== s.sheet) return 'gone'
        cur = shifted(cur, c.dRow, c.dCol)
      }
    }
    return text.includes(':') ? formatRange(cur) : formatAddress(cur.start)
  }
}

const onLines = (r: RangeAddress, c: { axis: 'row' | 'col'; from: number; to: number }) => { const x = c.axis === 'row' ? 'col' : 'row'; return r.start[x] >= c.from && r.end[x] <= c.to }
const inside = (r: RangeAddress, o: RangeAddress) => r.start.row >= o.start.row && r.end.row <= o.end.row && r.start.col >= o.start.col && r.end.col <= o.end.col
const overlaps = (r: RangeAddress, o: RangeAddress) => r.start.row <= o.end.row && r.end.row >= o.start.row && r.start.col <= o.end.col && r.end.col >= o.start.col
const shifted = (r: RangeAddress, dr: number, dc: number): RangeAddress => ({ start: { row: r.start.row + dr, col: r.start.col + dc }, end: { row: r.end.row + dr, col: r.end.col + dc } })
const sameArea = (a: RangeAddress, b: RangeAddress) => a.start.row === b.start.row && a.start.col === b.start.col && a.end.row === b.end.row && a.end.col === b.end.col

/** The log, prepared for replay. */
export class History {
  private steps: Omit<Step, 'sheet'>[] = []
  private copies = new Map<string, { from: string; at: number }>()

  constructor(order: { id: string; name: string }[], log: readonly StructuralLogEntry[] | null) {
    let sheets = order.map((s) => ({ ...s }))
    const push = (change: StructuralChange) => {
      const now = sheets
      this.steps.push({
        change,
        book: { sheets: now, getSheet: (id: string) => now.find((s) => s.id === id), getSheetByName: (n: string) => now.find((s) => s.name.toLowerCase() === n.toLowerCase()) } as unknown as Workbook
      })
    }
    for (const e of log ?? []) {
      // Each step keeps the list it saw, so the list is replaced, never edited.
      switch (e.t) {
        case 'change':
          push(e.change)
          if (e.change.kind === 'renameSheet') { const { sheetId, newName } = e.change; sheets = sheets.map((s) => (s.id === sheetId ? { ...s, name: newName } : s)) }
          break
        case 'insert':
          sheets = [...sheets.slice(0, e.index), { id: e.id, name: e.name }, ...sheets.slice(e.index)]
          break
        case 'remove':
          push({ kind: 'deleteSheet', sheetId: e.id, name: e.name })
          sheets = sheets.filter((s) => s.id !== e.id)
          break
        case 'move': {
          const s = sheets.find((x) => x.id === e.id)
          if (s) { sheets = sheets.filter((x) => x !== s); sheets.splice(e.to, 0, s) }
          break
        }
        case 'copy':
          this.copies.set(e.to, { from: e.from, at: this.steps.length })
      }
    }
  }

  /** The sheet of the opened file a sheet's preserved content comes from, and whether it is a copy. */
  origin(sheetId: string): { id: string; copy: boolean } {
    let id = sheetId
    for (let c = this.copies.get(id); c; c = this.copies.get(id)) id = c.from
    return { id, copy: id !== sheetId }
  }

  /** Adjuster for content of a sheet, or (no sheet) for content whose references name their sheet. */
  adjuster(sheetId = ''): Adjuster {
    const parts: Step[][] = []
    let id = sheetId
    let end = this.steps.length
    for (;;) {
      const c = this.copies.get(id)
      const from = c ? c.at : 0
      parts.unshift(this.steps.slice(from, end).map((s) => ({ ...s, sheet: id })))
      if (!c) break
      end = c.at
      id = c.from
    }
    return new Adjuster(parts.flat())
  }
}
