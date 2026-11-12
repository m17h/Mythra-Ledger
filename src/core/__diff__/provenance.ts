/**
 * Excused provenance for one lockstep sequence: the LITERAL cells of the live workbook whose values
 * are copies of cells a known reference bug excused (or that differed only by reference cell order)
 * at the time they were copied. Paste (values / all / formulas), cut, fill, autofill, sort, pivot
 * output and duplicated sheets carry it; typing, clearing, deleting and pasting clean values remove
 * it. Positions follow inserts / deletes, and undo / redo restore the set recorded for the
 * document state they return to (keyed by `wb.historyToken`).
 *
 * The harness resyncs only when every remaining difference is a value difference on such a cell, or
 * downstream of one or of a cell excused at that step (harness.ts, "resync").
 */
import type { WB } from './impl'
import type { Op, R } from './ops'

const MAX_COLS = 16_384
const key = (row: number, col: number) => row * MAX_COLS + col

type Taint = Map<string, Set<number>>

const sheetAt = (wb: WB, s: number) => wb.sheets[((s % wb.sheets.length) + wb.sheets.length) % wb.sheets.length]
const box = (a: R) => ({ r1: Math.max(0, Math.min(a[0], a[2])), c1: Math.max(0, Math.min(a[1], a[3])), r2: Math.max(0, a[0], a[2]), c2: Math.max(0, a[1], a[3]) })
/** An upper bound of the cells a pivot at (row, col) over `src` writes (see touches). */
/**
 * The cells a fill reads and writes, its source line first: a single row (down) / column (right)
 * is filled from the line before it, so that line is its source; at the sheet's first row / column
 * the fill does nothing (null). Otherwise the box, whose first row / column is the source.
 */
const fillSpan = (op: Extract<Op, { k: 'fill' }>) => {
  const b = box(op.a)
  if (op.dir === 'down' ? b.r1 !== b.r2 : b.c1 !== b.c2) return b
  if (op.dir === 'down' ? b.r1 === 0 : b.c1 === 0) return null
  return op.dir === 'down' ? { ...b, r1: b.r1 - 1 } : { ...b, c1: b.c1 - 1 }
}
const pivotBox = (row: number, col: number, src: { r1: number; c1: number; r2: number; c2: number }) => ({ r1: row, c1: col, r2: row + (src.r2 - src.r1) + 3, c2: col + (src.c2 - src.c1) + 2 })

const colIndex = (letters: string) => [...letters].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1
const colLetters = (c: number) => {
  let s = ''
  for (c++; c > 0; c = Math.floor((c - 1) / 26)) s = String.fromCharCode(65 + ((c - 1) % 26)) + s
  return s
}

/** Pivot output reach (rows / cols from its location) assumed tainted when its source is. */
const PIVOT_ROWS = 64
const PIVOT_COLS = 32

export class Provenance {
  private taint: Taint = new Map()
  private byToken = new WeakMap<object, Taint>()
  /** Excused cells of the last comparison ("<sheetIndex>!<A1>", live positions at that time). */
  private excused = new Set<string>()

  /** Tainted cells, as "<sheetIndex>!<A1>" of the live workbook's current sheet order. */
  cells(wb: WB): Set<string> {
    const out = new Set<string>()
    wb.sheets.forEach((s, i) => {
      for (const k of this.taint.get(s.id) ?? []) {
        const row = Math.floor(k / MAX_COLS)
        out.add(`${i}!${colLetters(k - row * MAX_COLS)}${row + 1}`)
      }
    })
    return out
  }

  get size(): number {
    let n = 0
    for (const s of this.taint.values()) n += s.size
    return n
  }

  /** The cells excused (explained, or order-ambiguous) at the comparison that just ran. */
  setExcused(cells: Iterable<string>): void {
    this.excused = new Set(cells)
  }

  /** Is (sheet, row, col) of the CURRENT live state tainted or excused? */
  private carries(wb: WB, sheetId: string, row: number, col: number): boolean {
    if (this.taint.get(sheetId)?.has(key(row, col))) return true
    const i = wb.sheets.findIndex((s) => s.id === sheetId)
    return this.excused.has(`${i}!${colLetters(col)}${row + 1}`)
  }

  private any(wb: WB, sheetId: string, b: { r1: number; c1: number; r2: number; c2: number }): boolean {
    for (const k of this.taint.get(sheetId) ?? []) {
      const row = Math.floor(k / MAX_COLS), col = k - row * MAX_COLS
      if (row >= b.r1 && row <= b.r2 && col >= b.c1 && col <= b.c2) return true
    }
    const i = wb.sheets.findIndex((s) => s.id === sheetId)
    for (const id of this.excused) {
      const bang = id.indexOf('!')
      if (Number(id.slice(0, bang)) !== i) continue
      const m = /^([A-Z]+)(\d+)$/.exec(id.slice(bang + 1))!
      const row = Number(m[2]) - 1, col = colIndex(m[1])
      if (row >= b.r1 && row <= b.r2 && col >= b.c1 && col <= b.c2) return true
    }
    return false
  }

  /**
   * Does `op` (before it runs on `wb`) read or write a range holding an excused or tainted cell?
   * Only range ops count (set, clear, sort, cut, copy, fill, autofill, merge, format, pivot): a
   * structural edit or undo never "touches" excused data.
   */
  touches(op: Op, wb: WB): boolean {
    if (op.k === 'pivotRefresh') {
      // Every pivot re-reads its source and rewrites its output (seed 104691: an excused UNIQUE
      // spill in a source changes the pivot's cell index).
      for (const s of wb.sheets) {
        for (const p of s.props.pivots ?? []) {
          const src = p.source.range
          const b = { r1: Math.min(src.start.row, src.end.row), c1: Math.min(src.start.col, src.end.col), r2: Math.max(src.start.row, src.end.row), c2: Math.max(src.start.col, src.end.col) }
          if (this.any(wb, p.source.sheetId, b) || this.any(wb, s.id, pivotBox(p.location.row, p.location.col, b))) return true
        }
      }
      return false
    }
    if (!('s' in op) || !wb.sheets.length) return false
    const sheet = sheetAt(wb, op.s)
    const hit = (id: string, b: { r1: number; c1: number; r2: number; c2: number }) => this.any(wb, id, b)
    switch (op.k) {
      case 'set':
        return hit(sheet.id, { r1: op.r, c1: op.c, r2: op.r, c2: op.c })
      case 'clear': case 'sort': case 'merge': case 'unmerge': case 'fmt': case 'restore':
        return hit(sheet.id, box(op.a))
      case 'fill': {
        const b = fillSpan(op)
        return !!b && hit(sheet.id, b)
      }
      case 'move': {
        const b = box(op.a)
        const to = op.ts < 0 ? sheet : sheetAt(wb, op.ts)
        return hit(sheet.id, b) || hit(to.id, { r1: op.r, c1: op.c, r2: op.r + b.r2 - b.r1, c2: op.c + b.c2 - b.c1 })
      }
      case 'copy': {
        const to = op.ts < 0 ? sheet : sheetAt(wb, op.ts)
        const b = box(op.a), d = box(op.d)
        const [h, w] = op.transpose ? [b.c2 - b.c1 + 1, b.r2 - b.r1 + 1] : [b.r2 - b.r1 + 1, b.c2 - b.c1 + 1]
        return hit(sheet.id, b) || hit(to.id, { r1: d.r1, c1: d.c1, r2: Math.max(d.r2, d.r1 + h - 1), c2: Math.max(d.c2, d.c1 + w - 1) })
      }
      case 'autofill':
        return hit(sheet.id, box(op.tgt)) || hit(sheet.id, box(op.src))
      case 'pivot': {
        // Its source, and the area its output may cover: the "already data there" check reads it
        // (seed 100005: an excused spill there makes v1 refuse). A generous bound (the output has
        // at most a header, one row per source row and a total; a label column, a value column per
        // source column) only ever turns a difference into an incomplete, never into a pass.
        const b = box(op.a)
        const to = sheetAt(wb, op.ts)
        return hit(sheet.id, b) || hit(to.id, pivotBox(op.at[0], op.at[1], b))
      }
      default:
        return false
    }
  }

  /**
   * The taint after `op` runs on `wb` (computed from the state BEFORE it). Undo / redo are resolved
   * afterwards by commit (they return to a recorded state).
   */
  predict(op: Op, wb: WB): Taint {
    const next: Taint = new Map([...this.taint].map(([id, s]) => [id, new Set(s)]))
    const set = (id: string) => {
      let s = next.get(id)
      if (!s) next.set(id, (s = new Set()))
      return s
    }
    const clearBox = (id: string, b: { r1: number; c1: number; r2: number; c2: number }) => {
      const s = next.get(id)
      if (!s) return
      for (const k of [...s]) {
        const row = Math.floor(k / MAX_COLS), col = k - row * MAX_COLS
        if (row >= b.r1 && row <= b.r2 && col >= b.c1 && col <= b.c2) s.delete(k)
      }
    }
    const fillBox = (id: string, b: { r1: number; c1: number; r2: number; c2: number }) => {
      const s = set(id)
      for (let r = b.r1; r <= Math.min(b.r2, b.r1 + 2000); r++) for (let c = b.c1; c <= Math.min(b.c2, b.c1 + 200); c++) s.add(key(r, c))
    }
    if (op.k === 'undo' || op.k === 'redo' || op.k === 'recalc' || op.k === 'addSheet' || op.k === 'name' || op.k === 'unname') return next
    if (op.k === 'pivotRefresh') {
      for (const sheet of wb.sheets) {
        for (const p of sheet.props.pivots ?? []) {
          const src = p.source.range
          if (!this.any(wb, p.source.sheetId, { r1: src.start.row, c1: src.start.col, r2: src.end.row, c2: src.end.col })) continue
          fillBox(sheet.id, { r1: p.location.row, c1: p.location.col, r2: p.location.row + PIVOT_ROWS, c2: p.location.col + PIVOT_COLS })
        }
      }
      return next
    }
    const sheet = sheetAt(wb, op.s)
    const id = sheet.id
    switch (op.k) {
      case 'set':
        next.get(id)?.delete(key(op.r, op.c))
        break
      case 'clear':
        if (op.what !== 'formats') clearBox(id, box(op.a))
        break
      case 'ins':
      case 'del': {
        const s = next.get(id)
        if (!s) break
        const moved = new Set<number>()
        for (const k of s) {
          let row = Math.floor(k / MAX_COLS), col = k - row * MAX_COLS
          let p = op.axis === 'row' ? row : col
          if (op.k === 'ins') {
            if (p >= op.at) p += op.n
          } else if (p >= op.at + op.n) p -= op.n
          else if (p >= op.at) continue
          if (op.axis === 'row') row = p
          else col = p
          moved.add(key(row, col))
        }
        next.set(id, moved)
        break
      }
      case 'sort': {
        const b = box(op.a)
        if (this.any(wb, id, b)) fillBox(id, b)
        break
      }
      case 'move': {
        const b = box(op.a)
        const to = op.ts < 0 ? sheet : sheetAt(wb, op.ts)
        const carried: [number, number][] = []
        for (let r = b.r1; r <= b.r2; r++) for (let c = b.c1; c <= b.c2; c++) if (this.carries(wb, id, r, c)) carried.push([r - b.r1, c - b.c1])
        clearBox(id, b)
        clearBox(to.id, { r1: op.r, c1: op.c, r2: op.r + b.r2 - b.r1, c2: op.c + b.c2 - b.c1 })
        const s = set(to.id)
        for (const [dr, dc] of carried) s.add(key(op.r + dr, op.c + dc))
        break
      }
      case 'copy': {
        if (op.mode === 'formats') break
        const b = box(op.a)
        const to = op.ts < 0 ? sheet : sheetAt(wb, op.ts)
        const d = box(op.d)
        const [h, w] = op.transpose ? [b.c2 - b.c1 + 1, b.r2 - b.r1 + 1] : [b.r2 - b.r1 + 1, b.c2 - b.c1 + 1]
        const reach = { r1: d.r1, c1: d.c1, r2: Math.max(d.r2, d.r1 + h - 1), c2: Math.max(d.c2, d.c1 + w - 1) }
        const dirty = this.any(wb, id, b)
        clearBox(to.id, reach)
        if (dirty) fillBox(to.id, reach)
        break
      }
      case 'fill': {
        const b = fillSpan(op)
        if (!b) break
        if (op.dir === 'down') {
          for (let c = b.c1; c <= b.c2; c++) {
            const rest = { r1: b.r1 + 1, c1: c, r2: b.r2, c2: c }
            clearBox(id, rest)
            if (this.carries(wb, id, b.r1, c)) fillBox(id, rest)
          }
        } else {
          for (let r = b.r1; r <= b.r2; r++) {
            const rest = { r1: r, c1: b.c1 + 1, r2: r, c2: b.c2 }
            clearBox(id, rest)
            if (this.carries(wb, id, r, b.c1)) fillBox(id, rest)
          }
        }
        break
      }
      case 'autofill': {
        const src = box(op.src), tgt = box(op.tgt)
        const dirty = this.any(wb, id, src)
        clearBox(id, tgt)
        if (dirty) fillBox(id, tgt)
        else for (const k of this.taint.get(id) ?? []) {
          const row = Math.floor(k / MAX_COLS), col = k - row * MAX_COLS
          if (row >= src.r1 && row <= src.r2 && col >= src.c1 && col <= src.c2) set(id).add(k)
        }
        break
      }
      case 'deleteSheet':
        next.delete(id)
        break
      case 'pivot': {
        const src = box(op.a)
        const dest = sheetAt(wb, op.ts)
        if (this.any(wb, id, src)) fillBox(dest.id, { r1: op.at[0], c1: op.at[1], r2: op.at[0] + PIVOT_ROWS, c2: op.at[1] + PIVOT_COLS })
        break
      }
      default:
        break
    }
    return next
  }

  /**
   * Record the state after a step: `next` (from predict) when the op ran, or — for undo / redo —
   * the taint recorded for the document state returned to (`wb.historyToken`; kept as is if none).
   * A duplicated sheet inherits its source's taint (and its excused cells as copies).
   */
  commit(op: Op, wb: WB, next: Taint | null, before: string[]): void {
    if (op.k === 'undo' || op.k === 'redo') {
      const t = this.byToken.get(wb.historyToken)
      if (t) this.taint = new Map([...t].map(([id, s]) => [id, new Set(s)]))
    } else if (next) {
      this.taint = next
      if (op.k === 'dupSheet') {
        const fresh = wb.sheets.filter((s) => !before.includes(s.id))
        const src = before[((op.s % before.length) + before.length) % before.length]
        const i = wb.sheets.findIndex((s) => s.id === src)
        for (const s of fresh) {
          const copy = new Set(this.taint.get(src) ?? [])
          for (const id of this.excused) {
            const bang = id.indexOf('!')
            if (Number(id.slice(0, bang)) !== i) continue
            const m = /^([A-Z]+)(\d+)$/.exec(id.slice(bang + 1))!
            copy.add(key(Number(m[2]) - 1, colIndex(m[1])))
          }
          if (copy.size) this.taint.set(s.id, copy)
        }
      }
    }
    // Drop sheets that no longer exist.
    for (const id of [...this.taint.keys()]) if (!wb.sheets.some((s) => s.id === id)) this.taint.delete(id)
    this.byToken.set(wb.historyToken, new Map([...this.taint].map(([id, s]) => [id, new Set(s)])))
  }

  /** After a resync the live workbook is a fresh clone: carry the taint over by sheet position. */
  rebase(from: WB, to: WB): void {
    const next: Taint = new Map()
    from.sheets.forEach((s, i) => {
      const t = this.taint.get(s.id)
      if (t && to.sheets[i]) next.set(to.sheets[i].id, t)
    })
    this.taint = next
    this.byToken = new WeakMap()
    this.byToken.set(to.historyToken, new Map([...next].map(([id, s]) => [id, new Set(s)])))
  }
}
