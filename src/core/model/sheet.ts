import { cellKey, keyToAddress, MAX_COLS, type CellAddress, type RangeAddress } from './address'
import type { Cell, Comment, Hyperlink, SheetProps } from './types'

export function defaultSheetProps(name: string): SheetProps {
  return {
    name,
    showGridlines: true,
    showHeaders: true,
    zoom: 1,
    defaultRowHeight: 20,
    defaultColWidth: 64,
    merges: [],
    conditionalFormats: [],
    dataValidations: [],
    tables: [],
    charts: [],
    images: [],
    rowGroups: [],
    colGroups: []
  }
}

/**
 * Cell storage that tracks its own bounding box, so `usedRange()` is O(1) instead of a scan of
 * every cell (which costs ~100ms on a 4M-cell sheet and used to run after every edit).
 * Adding a cell grows the box; deleting a cell on its edge marks it stale (rescanned lazily).
 */
export class CellMap extends Map<number, Cell> {
  private minR = Infinity
  private maxR = -1
  private minC = Infinity
  private maxC = -1
  private stale = false

  override set(key: number, cell: Cell): this {
    if (!this.stale) {
      const row = Math.floor(key / MAX_COLS)
      const col = key - row * MAX_COLS
      if (row < this.minR) this.minR = row
      if (row > this.maxR) this.maxR = row
      if (col < this.minC) this.minC = col
      if (col > this.maxC) this.maxC = col
    }
    return super.set(key, cell)
  }

  override delete(key: number): boolean {
    const had = super.delete(key)
    if (had && !this.stale) {
      const row = Math.floor(key / MAX_COLS)
      const col = key - row * MAX_COLS
      if (row === this.minR || row === this.maxR || col === this.minC || col === this.maxC) this.stale = true
    }
    return had
  }

  override clear(): void {
    super.clear()
    this.minR = this.minC = Infinity
    this.maxR = this.maxC = -1
    this.stale = false
  }

  /** Bounding box of all stored cells (empty-but-styled ones included), or null. */
  bounds(): RangeAddress | null {
    if (this.stale) {
      this.stale = false
      this.minR = this.minC = Infinity
      this.maxR = this.maxC = -1
      for (const key of this.keys()) {
        const row = Math.floor(key / MAX_COLS)
        const col = key - row * MAX_COLS
        if (row < this.minR) this.minR = row
        if (row > this.maxR) this.maxR = row
        if (col < this.minC) this.minC = col
        if (col > this.maxC) this.maxC = col
      }
    }
    if (this.maxR < 0 || this.size === 0) return null
    return { start: { row: this.minR, col: this.minC }, end: { row: this.maxR, col: this.maxC } }
  }
}

/**
 * Raw sheet storage. Methods on this class do NOT record undo history and do
 * NOT emit change events — all user-visible mutations must go through
 * `Workbook` mutation methods (inside `workbook.transact`). Read freely.
 *
 * Sizes are in CSS pixels at zoom 1 (Excel default: col 64px ≈ 8.43 chars, row 20px = 15pt).
 */
export class Sheet {
  readonly id: string
  props: SheetProps
  /** Sparse cell storage keyed by cellKey(row, col). */
  readonly cells = new CellMap()
  readonly rowHeights = new Map<number, number>()
  readonly colWidths = new Map<number, number>()
  readonly hiddenRows = new Set<number>()
  readonly hiddenCols = new Set<number>()
  /** Whole-row / whole-column default style ids. */
  readonly rowStyles = new Map<number, number>()
  readonly colStyles = new Map<number, number>()
  readonly comments = new Map<number, Comment>()
  readonly hyperlinks = new Map<number, Hyperlink>()

  constructor(id: string, name: string) {
    this.id = id
    this.props = defaultSheetProps(name)
  }

  get name(): string {
    return this.props.name
  }

  getCell(row: number, col: number): Cell | undefined {
    return this.cells.get(cellKey(row, col))
  }

  getValue(row: number, col: number) {
    return this.cells.get(cellKey(row, col))?.value ?? null
  }

  rowHeight(row: number): number {
    if (this.hiddenRows.has(row)) return 0
    return this.rowHeights.get(row) ?? this.props.defaultRowHeight
  }

  colWidth(col: number): number {
    if (this.hiddenCols.has(col)) return 0
    return this.colWidths.get(col) ?? this.props.defaultColWidth
  }

  /** Effective style id for a cell, falling back to row then column style. */
  styleIdAt(row: number, col: number): number {
    return this.getCell(row, col)?.styleId ?? this.rowStyles.get(row) ?? this.colStyles.get(col) ?? 0
  }

  /** Bounding box of all non-empty cells, or null when the sheet is empty. */
  usedRange(): RangeAddress | null {
    return this.cells.bounds()
  }

  /** Iterate non-empty cells inside a range (efficient for sparse sheets). */
  *cellsInRange(range: RangeAddress): Generator<[CellAddress, Cell]> {
    const area = (range.end.row - range.start.row + 1) * (range.end.col - range.start.col + 1)
    if (area > this.cells.size * 4) {
      for (const [key, cell] of this.cells) {
        const a = keyToAddress(key)
        if (a.row >= range.start.row && a.row <= range.end.row && a.col >= range.start.col && a.col <= range.end.col) {
          yield [a, cell]
        }
      }
    } else {
      for (let row = range.start.row; row <= range.end.row; row++) {
        for (let col = range.start.col; col <= range.end.col; col++) {
          const cell = this.cells.get(cellKey(row, col))
          if (cell) yield [{ row, col }, cell]
        }
      }
    }
  }

  /** The merged range containing a cell, if any. */
  mergeAt(row: number, col: number): RangeAddress | undefined {
    return this.props.merges.find(
      (m) => row >= m.start.row && row <= m.end.row && col >= m.start.col && col <= m.end.col
    )
  }
}
