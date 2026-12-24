/**
 * Save mirror (renderer): knows which 4096-row blocks of each sheet changed since they were last
 * sent to the io-host, and takes revision-consistent snapshots without stopping the UI.
 *
 * - Dirty tracking: every write to a sheet's cell map (user edits, fills, structural shifts, and
 *   the engine's spill writes) marks its block; structural/name/sheet-list changes and row/column
 *   style changes mark whole sheets. Engine value writes into existing formula cells do not touch
 *   the map, so each clean block keeps its formula cells + the values it encoded and is re-checked
 *   at snapshot time. (Engine values-changed hook / Storage block revisions will replace both.)
 * - Snapshot (synchronous, O(dirty blocks)): records which blocks must be encoded and from then on
 *   captures the PREVIOUS cell of any key written in those blocks (copy-on-write), so encoding can
 *   proceed in small slices across frames while the user keeps editing, and still yields exactly
 *   the state at the snapshot.
 */
import { MAX_COLS } from '../../model/address'
import { SNAP_ERR, type Sheet } from '../../model/sheet'
import type { Workbook, ChangeSet } from '../../model/workbook'
import { errorText, isError, sameError, type Cell, type CellValue, type ErrorValue } from '../../model/types'
import { formatAddress, formatRange, parseRange } from '../../model/address'
import { modelFormulas } from '../fileFormulas'
import { BLOCK_ROWS, encodeBlock, encodeSnapshot, hasDynamicFormula, type StoreBlockSnapshot } from './blocks'
import type { BlockRef } from './assemble'

interface BlockState {
  key: string
  /** sheet.blockRevision(block) of the encoded content (Storage API), or -1 when unavailable. */
  revision: number
  formulaCells: Cell[]
  formulaValues: CellValue[]
  /** Some formula of this block is a dynamic array. */
  dynamic?: boolean
  /** Spill extents contributed by the spill cells of this block. */
  spills: [string, number, number][]
  /** Pictures in its cells (errorText). */
  pictures: string[]
}

interface SheetState {
  blocks: Map<number, BlockState>
  dirty: Set<number>
  all: boolean
  styleSig: string
  restore?: () => void
}

type StoreSheet = Sheet & { blockRevision?: (b: number) => number; snapshotBlock?: (b: number) => StoreBlockSnapshot }
const revisionOf = (sheet: Sheet, b: number): number => { const f = (sheet as StoreSheet).blockRevision; return f ? f.call(sheet, b) : -1 }

const sameValue = (a: CellValue, b: CellValue) => a === b || (isError(a) && isError(b) && sameError(a, b)) || (typeof a === 'number' && typeof b === 'number' && Number.isNaN(a) && Number.isNaN(b))

/** One in-flight snapshot's copy-on-write capture. */
interface Pending { blocks: Map<string, Set<number>>; before: Map<string, Map<number, Cell | undefined>> }

export interface SheetSnapshot {
  sheetId: string
  blocks: BlockRef[]
  /** Cells whose results spill, and how far. */
  dynamic: string[]
  ranges: Record<string, string>
  /** The sheet has dynamic arrays (spilling or not). */
  hasDynamic: boolean
  /** Pictures in cells (errorText). */
  pictures: string[]
}

export interface MirrorSnapshot {
  /** Encode the pending blocks (cooperatively; `yieldFn` is awaited between slices). */
  encode(yieldFn?: () => Promise<void>, budgetMs?: number): Promise<SheetSnapshot[]>
  /** The save failed or was abandoned: the encoded blocks were never stored by the host. */
  abandon(): void
  /** The host stored the blocks: they become the clean state. */
  commit(): void
}

let docCounter = 0

export class SaveMirror {
  readonly docId: string
  private sheets = new Map<string, SheetState>()
  private counter = 0
  private pending: Pending | null = null
  private off: () => void
  /** Engine whose onValuesChanged we follow (re-subscribed when the workbook's engine changes). */
  private engine: unknown = null
  private offEngine: (() => void) | null = null
  /** The engine reports every computed-value change: clean blocks need no value re-check. */
  private engineReports = false

  constructor(private wb: Workbook) {
    this.docId = `doc${Date.now().toString(36)}${(docCounter++).toString(36)}`
    this.off = wb.on(cs => this.onChange(cs))
  }

  /** Follow engine.onValuesChanged (Engine API): computed values dirty their blocks. */
  private followEngine(): void {
    const eng = this.wb.engine as { onValuesChanged?: (cb: (changed: Map<string, Set<number>>) => void) => () => void } | null
    if (eng === this.engine) return
    this.offEngine?.()
    this.offEngine = null
    this.engine = eng
    this.engineReports = typeof eng?.onValuesChanged === 'function'
    if (!this.engineReports) return
    this.offEngine = eng!.onValuesChanged!(changed => {
      for (const [sheetId, keys] of changed) {
        const st = this.sheets.get(sheetId)
        if (!st) continue
        for (const k of keys) st.dirty.add(Math.floor(Math.floor(k / MAX_COLS) / BLOCK_ROWS))
      }
    })
  }

  dispose(): void {
    this.offEngine?.()
    this.off()
    for (const s of this.sheets.values()) s.restore?.()
    this.sheets.clear()
  }

  /** Mark everything dirty (e.g. the io-host restarted and lost its cache). */
  invalidate(): void {
    for (const s of this.sheets.values()) { s.all = true; s.blocks.clear() }
  }

  private state(sheet: Sheet): SheetState {
    let st = this.sheets.get(sheet.id)
    if (!st) {
      st = { blocks: new Map(), dirty: new Set(), all: true, styleSig: styleSignature(sheet) }
      this.sheets.set(sheet.id, st)
      this.watch(sheet, st)
    }
    return st
  }

  /** Observe every write to the sheet's cell map (instance-level wrap; removed on dispose). */
  private watch(sheet: Sheet, st: SheetState): void {
    const cells = sheet.cells as unknown as { set(k: number, v: Cell): unknown; delete(k: number): boolean; get(k: number): Cell | undefined }
    const set = cells.set, del = cells.delete
    const touch = (k: number) => {
      const b = Math.floor(Math.floor(k / MAX_COLS) / BLOCK_ROWS)
      st.dirty.add(b)
      const p = this.pending
      if (p?.blocks.get(sheet.id)?.has(b)) {
        let before = p.before.get(sheet.id)
        if (!before) p.before.set(sheet.id, (before = new Map()))
        if (!before.has(k)) before.set(k, cells.get(k))
      }
    }
    const wrappedSet = function (this: unknown, k: number, v: Cell) { touch(k); return set.call(this, k, v) }
    const wrappedDelete = function (this: unknown, k: number) { touch(k); return del.call(this, k) }
    cells.set = wrappedSet
    cells.delete = wrappedDelete
    st.restore = () => {
      if (cells.set === wrappedSet) delete (cells as { set?: unknown }).set
      if (cells.delete === wrappedDelete) delete (cells as { delete?: unknown }).delete
    }
  }

  private onChange(cs: ChangeSet): void {
    if (cs.sheetList || cs.names || cs.structural.length) for (const s of this.sheets.values()) s.all = true
    // Row/column default styles feed every block's effective styles.
    for (const id of cs.layout) {
      const st = this.sheets.get(id), sheet = this.wb.getSheet(id)
      if (st && sheet) { const sig = styleSignature(sheet); if (sig !== st.styleSig) { st.styleSig = sig; st.all = true } }
    }
  }

  /** Synchronous snapshot of the sheets the host writes. */
  snapshot(sheets: Sheet[]): MirrorSnapshot {
    if (this.pending) throw new Error('A save snapshot is already in progress')
    this.followEngine()
    const pending: Pending = { blocks: new Map(), before: new Map() }
    const plans: { sheet: Sheet; st: SheetState; encode: number[]; keep: number[]; revs: Map<number, number>; bounds: ReturnType<Sheet['usedRange']>; rowStyles: Map<number, number>; colStyles: Map<number, number> }[] = []
    for (const sheet of sheets) {
      const st = this.state(sheet)
      const sig = styleSignature(sheet)
      if (sig !== st.styleSig) { st.styleSig = sig; st.all = true }
      const bounds = sheet.usedRange()
      const last = bounds ? Math.floor(bounds.end.row / BLOCK_ROWS) : -1
      const encode: number[] = [], keep: number[] = []
      for (let b = 0; b <= last; b++) {
        const known = st.blocks.get(b)
        // The store's block revision catches every store/removal (user edits, fills, structural
        // shifts, engine spill writes); in-place engine value writes are re-checked below.
        const rev = revisionOf(sheet, b)
        let clean = !st.all && !!known && !st.dirty.has(b) && (rev < 0 || known.revision < 0 || rev === known.revision)
        // Without the engine's change reports, verify formula caches of clean blocks.
        if (clean && !this.engineReports) {
          const fc = known!.formulaCells, fv = known!.formulaValues
          for (let i = 0, n = fc.length; i < n; i++) {
            const v = fc[i].value
            if (v !== fv[i] && !sameValue(v, fv[i])) { clean = false; break }
          }
        }
        if (clean) keep.push(b)
        else encode.push(b)
      }
      // Blocks past the used range are gone.
      for (const b of st.blocks.keys()) if (b > last) st.blocks.delete(b)
      st.all = false
      for (const b of encode) st.dirty.delete(b)
      pending.blocks.set(sheet.id, new Set(encode))
      plans.push({ sheet, st, encode, keep, revs: new Map(encode.map(b => [b, revisionOf(sheet, b)])), bounds, rowStyles: new Map(sheet.rowStyles), colStyles: new Map(sheet.colStyles) })
    }
    this.pending = pending
    // The names as they are now decide which formulas are dynamic arrays.
    const write = modelFormulas(this.wb)
    const fresh = new Map<string, Map<number, BlockState>>()
    // Snapshot isolation: copy-on-write above only sees cells.set/delete. Structural shifts
    // (row/column orders), bulk writes (sort) and engine value writes bypass it, so the first
    // mutation of the document while blocks are still unencoded freezes them all (typed store
    // copies, taken while the document is still exactly at the snapshot) before it proceeds.
    const done = new Map<string, Set<number>>(plans.map(p => [p.sheet.id, new Set<number>()]))
    const frozen = new Map<string, Map<number, { snap: StoreBlockSnapshot; state: BlockState }>>()
    let unhook: (() => void) | null = null
    const freeze = () => {
      unhook?.(); unhook = null
      for (const plan of plans) {
        const snapshotBlock = (plan.sheet as StoreSheet).snapshotBlock
        if (!snapshotBlock) continue
        const fz = new Map<number, { snap: StoreBlockSnapshot; state: BlockState }>()
        const fin = done.get(plan.sheet.id)!
        for (const b of plan.encode) {
          if (fin.has(b)) continue
          const snap = snapshotBlock.call(plan.sheet, b)
          fz.set(b, { snap, state: describeSnapshot('', plan.revs.get(b) ?? -1, plan.sheet, b, snap) })
        }
        frozen.set(plan.sheet.id, fz)
      }
    }
    if (plans.some(p => p.encode.length)) unhook = this.wb.onBeforeMutation(freeze)
    let finished = false
    const finish = () => { finished = true; unhook?.(); unhook = null; if (this.pending === pending) this.pending = null }
    return {
      encode: async (yieldFn, budgetMs = 8) => {
        const out: SheetSnapshot[] = []
        let t0 = performance.now()
        for (const plan of plans) {
          const { sheet, st } = plan
          const before = () => pending.before.get(sheet.id)
          const states = new Map<number, BlockState>()
          fresh.set(sheet.id, states)
          const refs: BlockRef[] = []
          const enc = new Set(plan.encode)
          const allBlocks = [...plan.encode, ...plan.keep].sort((a, b) => a - b)
          const width = plan.bounds ? plan.bounds.end.col - plan.bounds.start.col + 1 : 0
          // Dense sheets: look cells up by position. Very wide sparse sheets: one bucketing pass.
          const bucket = plan.encode.length && plan.bounds && plan.encode.length * BLOCK_ROWS * width > sheet.cells.size * 4 ? bucketByBlock(sheet, enc, before()) : null
          for (const b of allBlocks) {
            if (!enc.has(b)) { const known = st.blocks.get(b)!; refs.push({ ref: known.key, block: b }); states.set(b, known); continue }
            const rowStyles = plan.rowStyles, colStyles = plan.colStyles
            const toFile = (f: string) => write(f, sheet.id)
            const revAtSnapshot = plan.revs.get(b) ?? -1
            done.get(sheet.id)!.add(b)
            const fz = frozen.get(sheet.id)?.get(b)
            if (fz) {
              // Frozen before a mutation reached the document: exactly the snapshot state.
              const key = `${this.docId}:${sheet.id}:${b}:${++this.counter}`
              const block = encodeSnapshot(key, b, fz.snap, (r, col, own) => own || (rowStyles.size || colStyles.size ? rowStyles.get(r) ?? colStyles.get(col) ?? 0 : 0), toFile)
              if (block.n) { states.set(b, { ...fz.state, key, dynamic: hasDynamicFormula(block) }); refs.push(block) }
              if (yieldFn && performance.now() - t0 > budgetMs) { await yieldFn(); t0 = performance.now() }
              continue
            }
            const snapshotBlock = (sheet as StoreSheet).snapshotBlock
            // Fast path: no write reached this block since the snapshot, so the store's typed copy
            // IS the snapshot state (no Cell objects, no per-position lookups).
            if (snapshotBlock && revAtSnapshot >= 0 && revisionOf(sheet, b) === revAtSnapshot && !before()?.size) {
              const snap = snapshotBlock.call(sheet, b)
              const key = `${this.docId}:${sheet.id}:${b}:${++this.counter}`
              const block = encodeSnapshot(key, b, snap, (r, col, own) => own || (rowStyles.size || colStyles.size ? rowStyles.get(r) ?? colStyles.get(col) ?? 0 : 0), toFile)
              if (block.n) { states.set(b, { ...describeSnapshot(key, revAtSnapshot, sheet, b, snap), dynamic: hasDynamicFormula(block) }); refs.push(block) }
              if (yieldFn && performance.now() - t0 > budgetMs) { await yieldFn(); t0 = performance.now() }
              continue
            }
            const keys: number[] = [], cells: Cell[] = []
            const pick = (k: number) => {
              const bm = before()
              const c = bm?.has(k) ? bm.get(k) : sheet.cells.get(k)
              if (c) { keys.push(k); cells.push(c) }
            }
            if (bucket) {
              const ks = bucket.get(b) ?? []
              ks.sort((x, y) => x - y)
              for (const k of ks) pick(k)
            } else if (plan.bounds) {
              const r0 = Math.max(b * BLOCK_ROWS, plan.bounds.start.row), r1 = Math.min(b * BLOCK_ROWS + BLOCK_ROWS - 1, plan.bounds.end.row)
              for (let r = r0; r <= r1; r++) for (let c = plan.bounds.start.col; c <= plan.bounds.end.col; c++) pick(r * MAX_COLS + c)
            }
            const key = `${this.docId}:${sheet.id}:${b}:${++this.counter}`
            const block = encodeBlock(key, b, keys, cells, (r, col, c) => c.styleId || (rowStyles.size || colStyles.size ? rowStyles.get(r) ?? colStyles.get(col) ?? 0 : 0), toFile)
            // Empty blocks are never sent, so they never become "known" (re-checked next time).
            if (block.n) { states.set(b, { ...describe(key, revAtSnapshot, keys, cells), dynamic: hasDynamicFormula(block) }); refs.push(block) }
            if (yieldFn && performance.now() - t0 > budgetMs) { await yieldFn(); t0 = performance.now() }
          }
          // Spill extents: union over all blocks.
          const dynamic = new Set<string>()
          const ranges: Record<string, string> = {}, pictures = new Set<string>()
          for (const s of states.values()) {
            for (const p of s.pictures) pictures.add(p)
            for (const [parent, r, c] of s.spills) {
              dynamic.add(parent)
              const prior = ranges[parent] ? parseRange(ranges[parent]) : null
              const start = parseRange(parent)!.start
              ranges[parent] = formatRange({ start, end: { row: Math.max(r, prior?.end.row ?? r), col: Math.max(c, prior?.end.col ?? c) } })
            }
          }
          out.push({ sheetId: sheet.id, blocks: refs, dynamic: [...dynamic], ranges, pictures: [...pictures], hasDynamic: dynamic.size > 0 || [...states.values()].some(s => s.dynamic) })
        }
        unhook?.(); unhook = null
        return out
      },
      abandon: () => {
        if (finished) return
        // Nothing was stored: the blocks we meant to send are dirty again.
        for (const plan of plans) for (const b of plan.encode) plan.st.dirty.add(b)
        finish()
      },
      commit: () => {
        if (finished) return
        for (const plan of plans) {
          const states = fresh.get(plan.sheet.id)
          if (!states) { for (const b of plan.encode) plan.st.dirty.add(b); continue }
          for (const b of plan.encode) { const s = states.get(b); if (s) plan.st.blocks.set(b, s); else plan.st.blocks.delete(b) }
        }
        finish()
      }
    }
  }
}

/** Block state from a store snapshot: formula / spill cells are objects in the store (cheap get). */
function describeSnapshot(key: string, revision: number, sheet: Sheet, block: number, snap: StoreBlockSnapshot): BlockState {
  const keys: number[] = [], cells: Cell[] = []
  const base = block * BLOCK_ROWS
  for (let i = 0; i < snap.keys.length; i++) {
    if (snap.formulas[i] === undefined && !(snap.flags[i] & 1)) continue
    const dr = Math.floor(snap.keys[i] / MAX_COLS)
    const k = (base + dr) * MAX_COLS + (snap.keys[i] - dr * MAX_COLS)
    const c = sheet.cells.get(k)
    if (c) { keys.push(k); cells.push(c) }
  }
  const pictures = snap.strings.filter((s) => s.includes('\u0001{'))
  return { ...describe(key, revision, keys, cells), pictures: snap.tags.includes(SNAP_ERR) ? pictures : [] }
}

function describe(key: string, revision: number, keys: number[], cells: Cell[]): BlockState {
  const formulaCells: Cell[] = [], formulaValues: CellValue[] = [], spills: [string, number, number][] = [], pictures = new Set<string>()
  for (let i = 0; i < cells.length; i++) {
    const c = cells[i]
    const r = Math.floor(keys[i] / MAX_COLS), col = keys[i] - r * MAX_COLS
    if (c.formula !== undefined) { formulaCells.push(c); formulaValues.push(c.value) }
    if (isError(c.value) && (c.value.picture || c.value.data)) pictures.add(errorText(c.value as ErrorValue))
    if (c.spillParent) spills.push([formatAddress(c.spillParent), r, col])
  }
  return { key, revision, formulaCells, formulaValues, spills, pictures: [...pictures] }
}

function bucketByBlock(sheet: Sheet, blocks: Set<number>, before: Map<number, Cell | undefined> | undefined): Map<number, number[]> {
  const out = new Map<number, number[]>()
  const add = (k: number) => {
    const b = Math.floor(Math.floor(k / MAX_COLS) / BLOCK_ROWS)
    if (!blocks.has(b)) return
    let l = out.get(b)
    if (!l) out.set(b, (l = []))
    l.push(k)
  }
  for (const k of sheet.cells.keys()) add(k)
  if (before) for (const k of before.keys()) if (!sheet.cells.has(k)) add(k)
  return out
}

function styleSignature(sheet: Sheet): string {
  if (!sheet.rowStyles.size && !sheet.colStyles.size) return ''
  return [...sheet.rowStyles].join(';') + '|' + [...sheet.colStyles].join(';')
}
