import { MAX_COLS } from './address'

/**
 * A `Set<number>` of cell keys for ChangeSet.cells, backed by per-column change flags of a block
 * (rows [top, top + n), columns [c1, c1 + flags.length)) instead of millions of hashed keys.
 * Iterates the block's flagged keys row by row (or in reverse, like an undo marks them), then any
 * keys added later — the same order the equivalent per-cell marks would have produced.
 * Bit `bit` of flags[j][i] marks cellKey(top + i, c1 + j).
 */
export class BlockKeySet implements Set<number> {
  private readonly extra = new Set<number>()
  private readonly removed = new Set<number>()

  constructor(
    private readonly top: number,
    private readonly c1: number,
    private readonly n: number,
    private readonly flags: Uint8Array[],
    private readonly bit: number,
    private readonly count: number,
    private readonly reverse: boolean
  ) {}

  /** The block (logical rows top..top+rows-1, columns c1..c1+cols-1) the flags describe. */
  get block(): { top: number; c1: number; rows: number; cols: number } {
    return { top: this.top, c1: this.c1, rows: this.n, cols: this.flags.length }
  }

  /** Keys added outside the block's flags (other edits in the same change set). */
  get extraKeys(): ReadonlySet<number> {
    return this.extra
  }

  private inBlock(k: number): boolean {
    const row = Math.floor(k / MAX_COLS)
    const i = row - this.top
    const j = k - row * MAX_COLS - this.c1
    return i >= 0 && i < this.n && j >= 0 && j < this.flags.length && (this.flags[j][i] & this.bit) !== 0
  }
  get size(): number {
    return this.count - this.removed.size + this.extra.size
  }
  get [Symbol.toStringTag](): string {
    return 'Set'
  }
  has(k: number): boolean {
    return this.extra.has(k) || (!this.removed.has(k) && this.inBlock(k))
  }
  add(k: number): this {
    // A key deleted from the block and added again goes to the end, as in a native Set: it stays
    // in `removed` (hidden from the block walk) and joins `extra`.
    if (!this.has(k)) this.extra.add(k)
    return this
  }
  delete(k: number): boolean {
    if (this.extra.delete(k)) return true
    if (this.inBlock(k) && !this.removed.has(k)) {
      this.removed.add(k)
      return true
    }
    return false
  }
  clear(): void {
    this.extra.clear()
    for (const k of this.blockKeys()) this.removed.add(k)
  }
  private *blockKeys(): Generator<number> {
    const { top, c1, n, flags, bit } = this
    const m = flags.length
    if (this.reverse) {
      for (let i = n - 1; i >= 0; i--) for (let j = m - 1; j >= 0; j--) if (flags[j][i] & bit) yield (top + i) * MAX_COLS + c1 + j
    } else {
      for (let i = 0; i < n; i++) for (let j = 0; j < m; j++) if (flags[j][i] & bit) yield (top + i) * MAX_COLS + c1 + j
    }
  }
  *values(): SetIterator<number> {
    for (const k of this.blockKeys()) if (!this.removed.has(k)) yield k
    for (const k of this.extra) yield k
  }
  keys(): SetIterator<number> {
    return this.values()
  }
  *entries(): SetIterator<[number, number]> {
    for (const k of this.values()) yield [k, k]
  }
  [Symbol.iterator](): SetIterator<number> {
    return this.values()
  }
  forEach(fn: (v: number, v2: number, set: Set<number>) => void, thisArg?: unknown): void {
    for (const k of this.values()) fn.call(thisArg, k, k, this)
  }
}
