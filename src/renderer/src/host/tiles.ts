/**
 * Viewport tile codec. The host encodes a 64 × 32 block of a sheet into a few typed arrays; the UI
 * decodes it into the view replica's cell store (raw store writes: no history, no events).
 */
import { MAX_COLS, MAX_ROWS } from '@core/model/address'
import type { Sheet } from '@core/model/sheet'
import { errorFromText, errorText, type Cell, type CellValue } from '@core/model/types'
import type { CfEvaluator } from '../grid/cf'
import type { Workbook } from '@core/model/workbook'
import { sparklineIndex } from '../grid/sparklines'
import { groupSparkValues, valueRange } from '@core/charts/sparkline'
import { TILE_CELLS, TILE_COLS, TILE_ROWS, TT_ERR, TT_FALSE, TT_NULL, TT_NUM, TT_STR, TT_TRUE, type Tile } from './protocol'

/** Encode one tile of `sheet` (host side). `cf` adds precomputed conditional-format results. */
export function encodeTile(sheet: Sheet, tr: number, tc: number, rev: number, cf?: CfEvaluator | null, wb?: Workbook): Tile {
  const r0 = tr * TILE_ROWS
  const c0 = tc * TILE_COLS
  const idx: number[] = []
  const tags: number[] = []
  const nums: number[] = []
  const styles: number[] = []
  const strs: string[] = []
  const strIds = new Map<string, number>()
  const str = (s: string) => {
    let id = strIds.get(s)
    if (id === undefined) strIds.set(s, (id = strs.push(s) - 1))
    return id
  }
  let formulas: [number, string][] | undefined
  let arrays: Tile['arrays']
  let spills: Tile['spills']
  let cfs: Tile['cf']
  const b = sheet.cells.bounds()
  const rEnd = Math.min(r0 + TILE_ROWS, MAX_ROWS)
  const cEnd = Math.min(c0 + TILE_COLS, MAX_COLS)
  const useCf = !!cf && !cf.empty && cf.relevant({ start: { row: r0, col: c0 }, end: { row: rEnd - 1, col: cEnd - 1 } })
  if (b && b.start.row < rEnd && b.end.row >= r0 && b.start.col < cEnd && b.end.col >= c0) {
    const ra = Math.max(r0, b.start.row), rb = Math.min(rEnd - 1, b.end.row)
    const ca = Math.max(c0, b.start.col), cb = Math.min(cEnd - 1, b.end.col)
    for (let r = ra; r <= rb; r++) {
      const base = r * MAX_COLS
      for (let c = ca; c <= cb; c++) {
        const cell = sheet.cells.peek(base + c)
        if (!cell) continue
        const i = (r - r0) * TILE_COLS + (c - c0)
        const v = cell.value
        idx.push(i)
        styles.push(cell.styleId ?? 0)
        if (typeof v === 'number') { tags.push(TT_NUM); nums.push(v) }
        else if (typeof v === 'string') { tags.push(TT_STR); nums.push(str(v)) }
        else if (v === true) { tags.push(TT_TRUE); nums.push(0) }
        else if (v === false) { tags.push(TT_FALSE); nums.push(0) }
        else if (v && typeof v === 'object') { tags.push(TT_ERR); nums.push(str(errorText(v))) }
        else { tags.push(TT_NULL); nums.push(0) }
        if (cell.formula !== undefined) (formulas ??= []).push([i, cell.formula])
        if (cell.arrayRange) (arrays ??= []).push([i, cell.arrayRange])
        if (cell.spillParent) (spills ??= []).push([i, cell.spillParent])
      }
    }
  }
  if (useCf) {
    // Formats can apply to empty cells too (e.g. "blanks" rules), so visit the whole tile.
    for (let r = r0; r < rEnd; r++)
      for (let c = c0; c < cEnd; c++) {
        const res = cf!.evaluate(r, c)
        if (res) (cfs ??= []).push([(r - r0) * TILE_COLS + (c - c0), res])
      }
  }
  let spark: Tile['spark']
  const sparks = wb ? sparklineIndex(sheet) : null
  if (sparks) {
    for (const [key, e] of sparks) {
      const row = Math.floor(key / MAX_COLS), col = key - row * MAX_COLS
      if (row < r0 || row >= rEnd || col < c0 || col >= cEnd) continue
      const v = groupSparkValues(wb!, sheet.id, e.group, e.index)
      let gr: { min: number; max: number } | null = null
      if (e.group.minAxis === 'group' || e.group.maxAxis === 'group') {
        for (let k = 0; k < e.group.sparklines.length; k++) {
          const r = valueRange(groupSparkValues(wb!, sheet.id, e.group, k))
          if (r) gr = gr ? { min: Math.min(gr.min, r.min), max: Math.max(gr.max, r.max) } : r
        }
      }
      ;(spark ??= []).push([(row - r0) * TILE_COLS + (col - c0), { v, gr }])
    }
  }
  const t: Tile = {
    sheetId: sheet.id, tr, tc, rev,
    idx: Uint16Array.from(idx), tags: Uint8Array.from(tags), nums: Float64Array.from(nums), styles: Int32Array.from(styles), strs
  }
  if (formulas) t.formulas = formulas
  if (arrays) t.arrays = arrays
  if (spills) t.spills = spills
  if (cfs) t.cf = cfs
  if (spark) t.spark = spark
  return t
}

function valueOf(tile: Tile, i: number): CellValue {
  switch (tile.tags[i]) {
    case TT_NUM: return tile.nums[i]
    case TT_STR: return tile.strs[tile.nums[i]]
    case TT_TRUE: return true
    case TT_FALSE: return false
    case TT_ERR: return errorFromText(tile.strs[tile.nums[i]])
    default: return null
  }
}

/** Every logical cell key inside a tile that holds a cell (for eviction / replacement). */
export function tileKeys(tile: { tr: number; tc: number; idx: Uint16Array }): number[] {
  const r0 = tile.tr * TILE_ROWS, c0 = tile.tc * TILE_COLS
  const out: number[] = new Array(tile.idx.length)
  for (let k = 0; k < tile.idx.length; k++) {
    const i = tile.idx[k]
    out[k] = (r0 + ((i / TILE_COLS) | 0)) * MAX_COLS + c0 + (i % TILE_COLS)
  }
  return out
}

/**
 * Replace the replica's cells inside a tile with the tile's content (UI side). `previous` is the
 * key list installed for this tile before (cells there that the new tile lacks are removed).
 * Returns the installed key list.
 */
export function applyTile(sheet: Sheet, tile: Tile, previous: number[] | null): number[] {
  const keys = tileKeys(tile)
  if (previous) {
    if (previous.length) {
      const keep = new Set(keys)
      for (const k of previous) if (!keep.has(k)) sheet.cells.delete(k)
    }
  } else {
    // First install: the tile area may hold optimistic echoes or cells of an older tile record.
    const r0 = tile.tr * TILE_ROWS, c0 = tile.tc * TILE_COLS
    const b = sheet.cells.bounds()
    if (b && b.end.row >= r0 && b.start.row < r0 + TILE_ROWS && b.end.col >= c0 && b.start.col < c0 + TILE_COLS) {
      const keep = new Set(keys)
      for (let r = r0; r < r0 + TILE_ROWS && r < MAX_ROWS; r++)
        for (let c = c0; c < c0 + TILE_COLS && c < MAX_COLS; c++) {
          const k = r * MAX_COLS + c
          if (!keep.has(k) && sheet.cells.has(k)) sheet.cells.delete(k)
        }
    }
  }
  const formulas = tile.formulas ? new Map(tile.formulas) : null
  const arrays = tile.arrays ? new Map(tile.arrays) : null
  const spills = tile.spills ? new Map(tile.spills) : null
  for (let k = 0; k < keys.length; k++) {
    const i = tile.idx[k]
    const cell: Cell = { value: valueOf(tile, k) }
    const f = formulas?.get(i)
    if (f !== undefined) cell.formula = f
    const a = arrays?.get(i)
    if (a) cell.arrayRange = a
    const s = spills?.get(i)
    if (s) cell.spillParent = s
    if (tile.styles[k]) cell.styleId = tile.styles[k]
    sheet.cells.set(keys[k], cell)
  }
  return keys
}

/** Tile coordinates covering a cell range. */
export function tilesFor(r1: number, r2: number, c1: number, c2: number): { tr0: number; tr1: number; tc0: number; tc1: number } {
  return {
    tr0: Math.max(0, Math.floor(r1 / TILE_ROWS)),
    tr1: Math.floor(Math.min(MAX_ROWS - 1, r2) / TILE_ROWS),
    tc0: Math.max(0, Math.floor(c1 / TILE_COLS)),
    tc1: Math.floor(Math.min(MAX_COLS - 1, c2) / TILE_COLS)
  }
}

export { TILE_CELLS }
