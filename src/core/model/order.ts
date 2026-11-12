/**
 * Permanent row / column identities.
 *
 * Every logical row (and column) of a sheet has an id that never changes while the line exists:
 * cells, sizes, styles, comments and links are stored under ids, so inserting or deleting lines
 * only edits this order (a memmove of an Int32Array) instead of re-keying stored data.
 *
 *   ids[logical] = id          pos[id] = logical, or -1 when the line is not on the sheet
 *
 * A line leaves the sheet when it is deleted, or when an insert pushes it off the end; its id keeps
 * its data (held by the undo entry) and comes back unchanged on undo. Ids are never reused, so an
 * id seen once always means the same line. A fresh order is the identity (id = logical index) and
 * allocates no arrays until the first structural edit.
 */
/** Thrown (before anything changes) when an order has no ids left to issue; see Order.capacity. */
export class IdSpaceError extends RangeError {
  constructor(message: string) {
    super(message)
    this.name = 'IdSpaceError'
  }
}

export class Order {
  /** Number of logical lines (MAX_ROWS or MAX_COLS). */
  readonly length: number
  /**
   * Every id is < capacity: the physical-key radix for columns (PHYS_COLS), the signed 32-bit
   * limit for rows (ids live in Int32Arrays). allocate() refuses to go past it.
   */
  readonly capacity: number
  /** logical -> id; null while the order is the identity. */
  private ids: Int32Array | null = null
  /** id -> logical (-1 = off the sheet); valid for ids < next. */
  private where: Int32Array | null = null
  /** Next id to allocate; every id in [0, next) has been issued. */
  private next: number
  /** Bumped by every change of the order (including undo/redo). */
  revision = 0

  constructor(length: number, capacity = 0x7fffffff) {
    if (!(capacity >= length)) throw new RangeError(`Order capacity ${capacity} < length ${length}`)
    this.length = length
    this.capacity = capacity
    this.next = length
  }

  /** True when `count` more ids can be issued without reaching `capacity`. */
  canAllocate(count: number): boolean {
    return Number.isInteger(count) && count >= 0 && this.next + count <= this.capacity
  }

  /** True while no structural edit has happened (id === logical index). */
  get isIdentity(): boolean {
    return this.ids === null
  }

  /** One past the largest id ever issued: ids are always in [0, idLimit). */
  get idLimit(): number {
    return this.next
  }

  /** Id of the line at logical index `i` (0 <= i < length). */
  id(i: number): number {
    const ids = this.ids
    return ids === null ? i : ids[i]
  }

  /** Logical index of line `id`, or -1 when it is not on the sheet (deleted / pushed off). */
  pos(id: number): number {
    const w = this.where
    if (w === null) return id >= 0 && id < this.length ? id : -1
    return id >= 0 && id < this.next ? w[id] : -1
  }

  /** Ids of logical lines [from, to) as a new array. */
  slice(from: number, to: number): Int32Array {
    from = Math.max(0, from)
    to = Math.min(this.length, to)
    if (to <= from) return new Int32Array(0)
    if (this.ids === null) {
      const out = new Int32Array(to - from)
      for (let i = 0; i < out.length; i++) out[i] = from + i
      return out
    }
    return this.ids.slice(from, to)
  }

  /** Read-only view of logical -> id for the whole sheet (materializes the identity once). */
  view(): Int32Array {
    this.materialize()
    return this.ids!
  }

  private materialize(): void {
    if (this.ids !== null) return
    const n = this.length
    const ids = new Int32Array(n)
    for (let i = 0; i < n; i++) ids[i] = i
    const where = new Int32Array(Math.max(n + 1024, Math.ceil(n * 1.0625)))
    where.fill(-1)
    for (let i = 0; i < n; i++) where[i] = i
    this.ids = ids
    this.where = where
  }

  /** Issue `count` fresh ids (off the sheet until inserted). */
  allocate(count: number): Int32Array {
    if (!this.canAllocate(count)) throw new IdSpaceError(`Order.allocate(${count}): only ${this.capacity - this.next} of ${this.capacity} ids left`)
    this.materialize()
    const out = new Int32Array(count)
    const need = this.next + count
    if (need > this.where!.length) {
      const grown = new Int32Array(Math.min(this.capacity, Math.max(need, Math.ceil(this.where!.length * 1.5))))
      grown.fill(-1)
      grown.set(this.where!.subarray(0, this.next))
      this.where = grown
    }
    for (let i = 0; i < count; i++) out[i] = this.next + i
    this.next = need
    return out
  }

  /**
   * Insert lines at `at`: lines at/after `at` shift down by `ids.length` and the last ones fall off
   * the end. `ids` must be off the sheet (fresh from `allocate`, or previously removed).
   * Returns the ids that fell off, in logical order.
   */
  insert(at: number, ids: Int32Array): Int32Array {
    const n = this.length
    const count = ids.length
    if (at < 0 || at > n || count > n - at) throw new RangeError(`Order.insert(${at}, ${count}) out of range`)
    if (!count) return new Int32Array(0)
    this.materialize()
    const order = this.ids!
    const where = this.where!
    const dropped = order.slice(n - count, n)
    order.copyWithin(at + count, at, n - count)
    order.set(ids, at)
    for (let i = 0; i < count; i++) where[dropped[i]] = -1
    for (let i = at; i < n; i++) where[order[i]] = i
    this.revision++
    return dropped
  }

  /**
   * Remove lines [at, at + count): later lines shift up and `tail` (ids off the sheet, e.g. the ones
   * an insert pushed off, or fresh ones) fills the end. Returns the removed ids in logical order.
   */
  remove(at: number, count: number, tail: Int32Array): Int32Array {
    const n = this.length
    if (at < 0 || count < 0 || at + count > n || tail.length !== count) throw new RangeError(`Order.remove(${at}, ${count}) out of range`)
    if (!count) return new Int32Array(0)
    this.materialize()
    const order = this.ids!
    const where = this.where!
    const removed = order.slice(at, at + count)
    order.copyWithin(at, at + count, n)
    order.set(tail, n - count)
    for (let i = 0; i < count; i++) where[removed[i]] = -1
    for (let i = at; i < n; i++) where[order[i]] = i
    this.revision++
    return removed
  }

  /**
   * Move lines [from, from + count) so that they start at logical index `to` (in the order before
   * the move, `to` <= from or `to` >= from + count; `to` is where the block's first line lands
   * after it is taken out). Pure id move: no data is touched.
   */
  move(from: number, count: number, to: number): void {
    const n = this.length
    if (count <= 0 || from === to) return
    if (from < 0 || from + count > n || to < 0 || to + count > n) throw new RangeError(`Order.move(${from}, ${count}, ${to}) out of range`)
    this.materialize()
    const order = this.ids!
    const where = this.where!
    const block = order.slice(from, from + count)
    if (to < from) order.copyWithin(to + count, to, from)
    else order.copyWithin(from, from + count, to + count)
    order.set(block, to)
    const lo = Math.min(from, to)
    const hi = Math.max(from, to) + count
    for (let i = lo; i < hi; i++) where[order[i]] = i
    this.revision++
  }

  /** Reset to the identity (e.g. after a load that re-keyed everything densely). */
  resetIdentity(): void {
    this.ids = null
    this.where = null
    this.next = this.length
    this.revision++
  }
}
