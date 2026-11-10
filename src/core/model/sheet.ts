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
  readonly cells = new Map<number, Cell>()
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
    let minR = Infinity
    let minC = Infinity
    let maxR = -1
    let maxC = -1
    for (const key of this.cells.keys()) {
      const row = Math.floor(key / MAX_COLS)
      const col = key % MAX_COLS
      if (row < minR) minR = row
      if (row > maxR) maxR = row
      if (col < minC) minC = col
      if (col > maxC) maxC = col
    }
    if (maxR < 0) return null
    return { start: { row: minR, col: minC }, end: { row: maxR, col: maxC } }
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
