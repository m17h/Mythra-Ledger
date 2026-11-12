/**
 * Seeded random operation sequences for the differential suite.
 *
 * Ops are plain JSON (so a failing sequence prints as a ready-to-paste test) and refer to sheets by
 * POSITION (taken modulo the current sheet count when applied), never by id: any subsequence of a
 * generated sequence is still a valid sequence, which is what makes shrinking work.
 */

/** Inclusive range [row1, col1, row2, col2], 0-based. */
export type R = [number, number, number, number]
export type Axis = 'row' | 'col'

export type Op =
  | { k: 'set'; s: number; r: number; c: number; v: string }
  | { k: 'clear'; s: number; a: R; what: 'contents' | 'all' | 'formats' }
  | { k: 'ins' | 'del'; s: number; axis: Axis; at: number; n: number }
  | { k: 'sort'; s: number; a: R; keys: { col: number; desc?: boolean }[]; header?: boolean }
  | { k: 'move'; s: number; a: R; ts: number; r: number; c: number }
  | { k: 'copy'; s: number; a: R; ts: number; d: R; mode: 'all' | 'values' | 'formulas' | 'formats'; transpose?: boolean }
  | { k: 'fill'; s: number; a: R; dir: 'down' | 'right' }
  | { k: 'autofill'; s: number; src: R; tgt: R; series?: boolean }
  | { k: 'merge'; s: number; a: R }
  | { k: 'unmerge'; s: number; a: R }
  | { k: 'fmt'; s: number; a: R; p: number }
  | { k: 'size'; s: number; axis: Axis; i: number; px: number | null }
  | { k: 'hide'; s: number; axis: Axis; i: number; hidden: boolean }
  | { k: 'addSheet'; name?: string; at?: number }
  | { k: 'renameSheet'; s: number; name: string }
  | { k: 'deleteSheet'; s: number }
  | { k: 'dupSheet'; s: number }
  | { k: 'moveSheet'; s: number; to: number }
  | { k: 'name'; name: string; f: string; scope?: number }
  | { k: 'unname'; name: string }
  | { k: 'cf'; s: number; a: R; id: string; rule: 'expr' | 'cellIs'; f: string }
  | { k: 'dv'; s: number; a: R; id: string; type: 'list' | 'whole' | 'custom'; f: string[] }
  | { k: 'chart'; s: number; id: string; vals: string; cats?: string; name?: string; at: [number, number] }
  | { k: 'spark'; s: number; data: string; loc: R }
  | { k: 'pivot'; s: number; a: R; ts: number; at: [number, number]; rowField: number; valField: number }
  | { k: 'pivotRefresh' }
  /** Format a whole row / column (bold or fill). */
  | { k: 'lineFmt'; s: number; axis: Axis; i: number; p: number }
  /** Restore default formatting inside: a default-restoring style patch, or Clear Formats. */
  | { k: 'restore'; s: number; a: R; how: 'patch' | 'clearFormats' }
  /** Define a table (header row = first row of `a`; column names are read from the header cells). */
  | { k: 'table'; s: number; a: R; name: string }
  | { k: 'comment'; s: number; r: number; c: number; text: string }
  | { k: 'link'; s: number; r: number; c: number; target: string }
  /** A legacy CSE array formula over `a` (every cell holds the formula and the array range). */
  | { k: 'cse'; s: number; a: R; f: string }
  | { k: 'undo' }
  | { k: 'redo' }
  | { k: 'recalc' }

export const STYLE_PATCHES = [
  { font: { bold: true } },
  { numberFormat: '0.00' },
  { fill: { color: '#FFFF00' } },
  { numberFormat: 'yyyy-mm-dd' },
  { font: { italic: true, color: '#FF0000' } },
  { alignment: { horizontal: 'center' } },
  { numberFormat: '0%' },
  { font: { bold: undefined } }
] as const

/** Line styles for lineFmt, and the patch that restores default formatting for restore/patch. */
export const LINE_PATCHES = [{ font: { bold: true } }, { fill: { color: '#C6EFCE' } }] as const
export const RESTORE_PATCH = { font: { bold: undefined }, fill: { color: undefined } } as const

/** mulberry32: tiny, fast, good enough, and identical everywhere. */
export function rng(seed: number): () => number {
  let a = seed >>> 0
  return () => {
    a = (a + 0x6d2b79f5) >>> 0
    let t = a
    t = Math.imul(t ^ (t >>> 15), t | 1)
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61)
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296
  }
}

export interface GenOptions {
  /** Rows / cols of the "busy" area most ops touch. */
  rows?: number
  cols?: number
  steps?: number
  /** Inject formula-template runs (default true; false reproduces sequences from before 2026-11-11 18:20). */
  formulaRuns?: boolean
  /** Inject the coverage scenarios (default true; false reproduces sequences from before 2026-11-11 20:30). */
  coverage?: boolean
}

/** Sheet names the generator uses: some need quoting in formulas, one has an apostrophe. */
export const SHEET_NAMES = ['Sheet2', 'My Sheet', "Bob's", 'Data 2024', 'Q1', 'Sheet1']
export const DEFINED_NAMES = ['Rate', 'Data', 'Total', 'Lookup']

const colL = (c: number) => String.fromCharCode(65 + c)

export function generate(seed: number, opts: GenOptions = {}): Op[] {
  const R = rng(seed)
  const ROWS = opts.rows ?? [6, 8, 10, 10, 12, 16][seed % 6]
  const COLS = opts.cols ?? [4, 6, 6, 8][seed % 4]
  const steps = opts.steps ?? 30
  const int = (lo: number, hi: number) => lo + Math.floor(R() * (hi - lo + 1))
  const pick = <T>(xs: readonly T[]): T => xs[Math.floor(R() * xs.length)]
  const chance = (p: number) => R() < p
  const sheet = () => (chance(0.75) ? 0 : int(0, 3))
  let ids = 0

  // ---- references -------------------------------------------------------------------------
  const sheetPrefix = (): string => {
    if (!chance(0.18)) return ''
    const n = pick(SHEET_NAMES)
    return (/^[A-Za-z_][A-Za-z0-9_]*$/.test(n) && !/^[A-Za-z]{1,3}\d+$/.test(n) ? n : `'${n.replace(/'/g, "''")}'`) + '!'
  }
  const absMix = () => pick(['', '', '', '$', '$c', '$r'] as const)
  const cellRef = (r = int(0, ROWS + 1), c = int(0, COLS)): string => {
    const m = absMix()
    const ac = m === '$' || m === '$c' ? '$' : ''
    const ar = m === '$' || m === '$r' ? '$' : ''
    return `${ac}${colL(c)}${ar}${r + 1}`
  }
  const rangeRef = (): string => {
    const kind = R()
    if (kind < 0.12) {
      const c1 = int(0, COLS), c2 = Math.min(COLS + 1, c1 + int(0, 2))
      const d = chance(0.3) ? '$' : ''
      return `${d}${colL(c1)}:${d}${colL(c2)}`
    }
    if (kind < 0.17) {
      const r1 = int(0, ROWS), r2 = r1 + int(0, 2)
      return `${r1 + 1}:${r2 + 1}`
    }
    const r1 = int(0, ROWS), c1 = int(0, COLS)
    return `${cellRef(r1, c1)}:${cellRef(Math.min(ROWS + 2, r1 + int(0, 4)), Math.min(COLS + 1, c1 + int(0, 3)))}`
  }
  const ref = () => sheetPrefix() + cellRef()
  const rng_ = () => sheetPrefix() + rangeRef()
  const num = () => (chance(0.7) ? String(int(0, 20)) : String(Math.round(R() * 1000) / 100))
  const str = () => `"${pick(['a', 'b', 'apple', 'x y', '', 'B'])}"`
  const crit = () => pick([`">5"`, `"<3"`, `"a"`, `"<>"`, '2', `"=apple"`, ref()])

  const expr = (d: number): string => {
    if (d <= 0) return pick([num, ref, ref, str] as const)()
    const k = R()
    if (k < 0.12) return num()
    if (k < 0.3) return ref()
    if (k < 0.42) return `${expr(d - 1)}${pick(['+', '-', '*', '/', '&', '=', '<', '>=', '^'])}${expr(d - 1)}`
    if (k < 0.45) return `(${expr(d - 1)})`
    if (k < 0.47) return pick(['1/0', 'NA()', '#REF!', '#N/A', '-' + ref()])
    if (k < 0.5) return pick(DEFINED_NAMES)
    const fns: (() => string)[] = [
      () => `SUM(${rng_()})`,
      () => `SUM(${rng_()},${expr(d - 1)})`,
      () => `SUMIF(${rng_()},${crit()})`,
      () => `SUMIF(${rng_()},${crit()},${rng_()})`,
      () => `COUNTIF(${rng_()},${crit()})`,
      () => `VLOOKUP(${expr(d - 1)},${rng_()},${int(1, 3)},${pick(['FALSE', 'TRUE', '0'])})`,
      () => `INDEX(${rng_()},${int(1, 4)}${chance(0.5) ? ',' + int(1, 3) : ''})`,
      () => `MATCH(${expr(d - 1)},${rng_()},0)`,
      () => `INDEX(${rng_()},MATCH(${expr(d - 1)},${rng_()},0))`,
      () => `OFFSET(${ref()},${int(-1, 3)},${int(-1, 2)}${chance(0.5) ? `,${int(1, 3)},${int(1, 2)}` : ''})`,
      () => `SUM(OFFSET(${ref()},0,0,${int(1, 4)},${int(1, 3)}))`,
      () => `INDIRECT("${pick(['', 'Sheet2!', "'My Sheet'!"])}${colL(int(0, COLS))}${int(1, ROWS)}")`,
      () => `INDIRECT("${colL(int(0, COLS))}"&${int(1, ROWS)})`,
      () => `ROW(${chance(0.7) ? ref() : ''})`,
      () => `COLUMN(${chance(0.7) ? ref() : ''})`,
      () => `ROWS(${rng_()})`,
      () => `SEQUENCE(${int(1, 4)}${chance(0.6) ? ',' + int(1, 3) : ''})`,
      () => `FILTER(${rangeRef()},${rangeRef()}>${int(0, 5)},"none")`,
      () => `SORT(${rangeRef()})`,
      () => `UNIQUE(${rangeRef()})`,
      () => `TRANSPOSE(${rangeRef()})`,
      () => `IF(${expr(d - 1)}>${int(0, 9)},${expr(d - 1)},${expr(d - 1)})`,
      () => `IFERROR(${expr(d - 1)},${pick(['-1', '"err"', '0'])})`,
      () => `${pick(['COUNT', 'COUNTA', 'AVERAGE', 'MAX', 'MIN', 'PRODUCT'])}(${rng_()})`,
      () => `CONCAT(${expr(d - 1)},${str()})`,
      () => `LEN(${expr(d - 1)})`,
      () => `ROUND(${expr(d - 1)},${int(0, 2)})`,
      () => `ABS(${expr(d - 1)})`,
      () => `AND(${expr(d - 1)},${expr(d - 1)})`,
      () => `SUMPRODUCT(${rangeRef()},${rangeRef()})`,
      () => `ISBLANK(${ref()})`,
      () => `ISERROR(${expr(d - 1)})`,
      () => `XLOOKUP(${expr(d - 1)},${rangeRef()},${rangeRef()},"nf")`
    ]
    return pick(fns)()
  }
  const formula = () => '=' + expr(int(1, 3))
  const literal = (): string => {
    const k = R()
    if (k < 0.55) return num()
    if (k < 0.75) return pick(['a', 'b', 'apple', 'x y', 'B', 'Total'])
    if (k < 0.82) return pick(['TRUE', 'FALSE'])
    if (k < 0.86) return pick(['#N/A', '#DIV/0!'])
    if (k < 0.9) return pick(['5%', '1/2/2024', '$3.50', '1e3'])
    if (k < 0.95) return "'" + int(0, 9)
    return ''
  }
  const input = () => (chance(0.45) ? formula() : literal())

  // ---- ranges ------------------------------------------------------------------------------
  const area = (maxH = 4, maxW = 3): R => {
    const r = int(0, ROWS), c = int(0, COLS)
    return [r, c, r + int(0, maxH - 1), c + int(0, maxW - 1)]
  }
  const bandAt = (axis: 'row' | 'col') => {
    const max = axis === 'row' ? ROWS : COLS
    const k = R()
    if (k < 0.15) return 0
    if (k < 0.25) return max + int(0, 2)
    if (k < 0.27) return axis === 'row' ? 1048570 : 16380
    return int(1, max)
  }

  // ---- ops ---------------------------------------------------------------------------------
  const out: Op[] = []
  // Seed some content first so structural ops have something to move.
  const prefill = int(6, 14)
  for (let i = 0; i < prefill; i++) out.push({ k: 'set', s: chance(0.85) ? 0 : 1, r: int(0, ROWS), c: int(0, COLS), v: input() })
  if (chance(0.5)) out.splice(int(0, out.length), 0, { k: 'addSheet', name: pick(SHEET_NAMES) })

  type W = [number, () => Op]
  const table: W[] = [
    [28, () => ({ k: 'set', s: sheet(), r: int(0, ROWS), c: int(0, COLS), v: input() })],
    [3, () => ({ k: 'clear', s: sheet(), a: area(), what: pick(['contents', 'contents', 'all', 'formats'] as const) })],
    [5, () => { const axis = pick(['row', 'col'] as const); return { k: 'ins', s: sheet(), axis, at: bandAt(axis), n: pick([1, 1, 1, 2, 3]) } }],
    [5, () => { const axis = pick(['row', 'col'] as const); return { k: 'del', s: sheet(), axis, at: bandAt(axis), n: pick([1, 1, 1, 2, 3]) } }],
    [3, () => {
      const a = area(6, 3)
      const keys = [{ col: int(a[1], a[3]), ...(chance(0.4) ? { desc: true } : {}) }]
      if (chance(0.3)) keys.push({ col: int(a[1], a[3]) })
      return { k: 'sort', s: sheet(), a, keys, ...(chance(0.3) ? { header: true } : {}) }
    }],
    [4, () => ({ k: 'move', s: sheet(), a: area(3, 2), ts: chance(0.85) ? -1 : int(0, 2), r: int(0, ROWS), c: int(0, COLS) })],
    [4, () => {
      const r = int(0, ROWS), c = int(0, COLS)
      const tile = chance(0.2)
      return { k: 'copy', s: sheet(), a: area(3, 2), ts: chance(0.85) ? -1 : int(0, 2), d: [r, c, r + (tile ? int(1, 5) : 0), c + (tile ? int(1, 3) : 0)], mode: pick(['all', 'all', 'values', 'formulas', 'formats'] as const), ...(chance(0.1) ? { transpose: true } : {}) }
    }],
    [3, () => ({ k: 'fill', s: sheet(), a: area(5, 3), dir: pick(['down', 'right'] as const) })],
    [2, () => {
      const r = int(0, ROWS), c = int(0, COLS), h = int(1, 2)
      const down = chance(0.6)
      const src: R = [r, c, r + h - 1, c + (down ? int(0, 1) : 0)]
      const tgt: R = down ? [r, c, r + h - 1 + int(1, 4), src[3]] : [r, c, src[2], c + int(1, 3)]
      return { k: 'autofill', s: sheet(), src, tgt, ...(chance(0.5) ? { series: true } : {}) }
    }],
    [2, () => ({ k: 'merge', s: sheet(), a: area(2, 3) })],
    [1, () => ({ k: 'unmerge', s: sheet(), a: area(3, 3) })],
    [3, () => ({ k: 'fmt', s: sheet(), a: area(3, 3), p: int(0, STYLE_PATCHES.length - 1) })],
    [1, () => ({ k: 'size', s: sheet(), axis: pick(['row', 'col'] as const), i: int(0, ROWS), px: chance(0.8) ? int(10, 120) : null })],
    [1, () => ({ k: 'hide', s: sheet(), axis: pick(['row', 'col'] as const), i: int(0, ROWS), hidden: chance(0.7) })],
    [2, () => ({ k: 'addSheet', ...(chance(0.8) ? { name: pick(SHEET_NAMES) } : {}), ...(chance(0.3) ? { at: int(0, 2) } : {}) })],
    [2, () => ({ k: 'renameSheet', s: int(0, 3), name: pick(SHEET_NAMES) })],
    [1, () => ({ k: 'deleteSheet', s: int(1, 3) })],
    [1, () => ({ k: 'dupSheet', s: int(0, 2) })],
    [1, () => ({ k: 'moveSheet', s: int(0, 3), to: int(0, 3) })],
    [3, () => {
      const f = pick([() => sheetPrefix() + rangeRef().replace(/(^|:)([A-Z])/g, '$1$$$2'), () => num(), () => expr(1), () => `${pick(SHEET_NAMES.map((n) => `'${n.replace(/'/g, "''")}'`))}!$A$1:$B$4`])()
      return { k: 'name', name: pick(DEFINED_NAMES), f, ...(chance(0.25) ? { scope: int(0, 2) } : {}) }
    }],
    [1, () => ({ k: 'unname', name: pick(DEFINED_NAMES) })],
    [2, () => ({ k: 'cf', s: sheet(), a: area(4, 3), id: `cf${++ids}`, rule: pick(['expr', 'cellIs'] as const), f: expr(1) })],
    [2, () => {
      const type = pick(['list', 'whole', 'custom'] as const)
      const f = type === 'list' ? [chance(0.5) ? '=' + rangeRef() : 'Yes,No'] : type === 'whole' ? ['0', String(int(1, 50))] : [expr(1)]
      return { k: 'dv', s: sheet(), a: area(3, 2), id: `dv${++ids}`, type, f }
    }],
    [1, () => {
      const nm = pick(['Sheet1', 'Sheet2', "'My Sheet'"])
      const c = colL(int(0, COLS)), r1 = int(1, ROWS), r2 = r1 + int(1, 5)
      return { k: 'chart', s: sheet(), id: `ch${++ids}`, vals: `${nm}!$${c}$${r1}:$${c}$${r2}`, ...(chance(0.5) ? { cats: `${nm}!$A$${r1}:$A$${r2}` } : {}), ...(chance(0.3) ? { name: `${nm}!$${c}$${Math.max(1, r1 - 1)}` } : {}), at: [int(0, ROWS), int(0, COLS)] }
    }],
    [1, () => {
      const r = int(0, ROWS), c = int(0, COLS), n = int(1, 3)
      return { k: 'spark', s: sheet(), data: `${sheetPrefix()}${colL(c)}${r + 1}:${colL(c + int(1, 3))}${r + n}`, loc: [r, COLS + 1, r + n - 1, COLS + 1] }
    }],
    [1, () => {
      const a: R = [int(0, 3), int(0, 2), int(4, ROWS), 0]
      a[3] = a[1] + int(1, 2)
      return { k: 'pivot', s: 0, a, ts: chance(0.5) ? 0 : 1, at: [int(0, ROWS + 4), COLS + int(2, 4)], rowField: int(0, 1), valField: int(0, 2) }
    }],
    [1, () => ({ k: 'pivotRefresh' })],
    [10, () => ({ k: 'undo' })],
    [4, () => ({ k: 'redo' })],
    [1, () => ({ k: 'recalc' })]
  ]
  const total = table.reduce((t, [w]) => t + w, 0)
  while (out.length < prefill + steps) {
    let x = R() * total
    for (const [w, f] of table) {
      if ((x -= w) < 0) {
        out.push(f())
        const last = out[out.length - 1]
        // Undo runs: sometimes several in a row.
        if (last.k === 'undo' && chance(0.3)) out.push({ k: 'undo' })
        // Pivots need a header row: usually write labels (and some data) just before.
        if (last.k === 'pivot' && chance(0.8)) {
          const [r1, c1, r2, c2] = last.a
          const pre: Op[] = []
          for (let c = c1; c <= c2; c++) pre.push({ k: 'set', s: last.s, r: r1, c, v: pick(['Region', 'Amt', 'Qty', 'Item', 'amt']) })
          for (let r = r1 + 1; r <= Math.min(r2, r1 + 3); r++) pre.push({ k: 'set', s: last.s, r, c: c1, v: pick(['N', 'S', 'E']) }, { k: 'set', s: last.s, r, c: c2, v: num() })
          out.splice(out.length - 1, 0, ...pre)
        }
        break
      }
    }
  }
  injectLineStyleCombos(seed, out, ROWS, COLS)
  if (opts.formulaRuns !== false) injectFormulaRuns(seed, out, ROWS, COLS)
  if (opts.coverage !== false) injectCoverage(seed, out, ROWS, COLS)
  return out
}

/**
 * Line-style combos from a SEPARATE random stream (existing seeds keep their op sequences, plus the
 * injected ops): format a whole row or column, restore default formatting on a cell or range inside
 * it (patch or Clear Formats), and sometimes a structural op / sort / undo right after.
 */
function injectLineStyleCombos(seed: number, out: Op[], ROWS: number, COLS: number): void {
  const R = rng((seed ^ 0x5eed1e) >>> 0)
  const int = (lo: number, hi: number) => lo + Math.floor(R() * (hi - lo + 1))
  if (R() >= 0.35) return
  const combos = int(1, 2)
  for (let k = 0; k < combos; k++) {
    const axis: Axis = R() < 0.5 ? 'row' : 'col'
    const i = axis === 'row' ? int(0, ROWS) : int(0, COLS)
    const along = axis === 'row' ? int(0, COLS) : int(0, ROWS)
    const len = int(0, 2)
    const a: R = axis === 'row' ? [i, along, i + int(0, 1), along + len] : [along, i, along + len, i + int(0, 1)]
    const ops: Op[] = [
      { k: 'lineFmt', s: 0, axis, i, p: int(0, LINE_PATCHES.length - 1) },
      { k: 'restore', s: 0, a, how: R() < 0.5 ? 'patch' : 'clearFormats' }
    ]
    const after = R()
    if (after < 0.2) ops.push({ k: 'ins', s: 0, axis: R() < 0.5 ? 'row' : 'col', at: int(0, Math.max(ROWS, COLS)), n: 1 })
    else if (after < 0.35) ops.push({ k: 'del', s: 0, axis: R() < 0.5 ? 'row' : 'col', at: int(0, Math.max(ROWS, COLS)), n: 1 })
    else if (after < 0.5) ops.push({ k: 'sort', s: 0, a: [0, 0, ROWS, COLS], keys: [{ col: int(0, COLS) }] })
    else if (after < 0.7) ops.push({ k: 'undo' })
    out.splice(int(0, out.length), 0, ...ops)
  }
}

/**
 * Runs of one relative formula template (what the engine's formula groups are built from, see
 * CELLAR_GROUPS / CELLAR_GROUP_MIN): source values, a formula filled down a column, then sometimes
 * an edit inside the run (breaking it), an edit of a source value, insert / delete / sort / undo.
 * Separate random stream, so the rest of every sequence is unchanged.
 */
const RUN_TEMPLATES: ((src: string, row: number, col: string) => string)[] = [
  (a, r) => `=${a}${r}*2`,
  (a, r) => `=SUM($${a}$1:${a}${r})`,
  (a, r) => `=IF(${a}${r}>5,${a}${r},0)`,
  (a, r, c) => `=${a}${r}+${c}${Math.max(1, r - 1)}`,
  (a, r) => `=${a}${r}&"x"`,
  (a, r) => `=ROUND(${a}${r}/3,1)+$${a}$1`
]

function injectFormulaRuns(seed: number, out: Op[], ROWS: number, COLS: number): void {
  const R = rng((seed ^ 0x9b0f) >>> 0)
  const int = (lo: number, hi: number) => lo + Math.floor(R() * (hi - lo + 1))
  if (R() >= 0.3) return
  const L = (c: number) => String.fromCharCode(65 + c)
  const src = int(0, Math.max(0, COLS - 2)), col = int(src + 1, COLS)
  const r1 = int(0, Math.max(0, ROWS - 4)), r2 = Math.min(ROWS + 4, r1 + int(3, 12))
  const ops: Op[] = []
  for (let r = r1; r <= r2; r++) if (R() < 0.7) ops.push({ k: 'set', s: 0, r, c: src, v: String(int(0, 20)) })
  ops.push({ k: 'set', s: 0, r: r1, c: col, v: RUN_TEMPLATES[int(0, RUN_TEMPLATES.length - 1)](L(src), r1 + 1, L(col)) })
  ops.push({ k: 'fill', s: 0, a: [r1, col, r2, col], dir: 'down' })
  const inside = () => int(r1, r2)
  const after = R()
  if (after < 0.2) ops.push({ k: 'set', s: 0, r: inside(), c: src, v: String(int(0, 20)) })
  else if (after < 0.35) ops.push({ k: 'set', s: 0, r: inside(), c: col, v: R() < 0.5 ? String(int(0, 9)) : `=${L(src)}1` })
  else if (after < 0.5) ops.push({ k: 'ins', s: 0, axis: 'row', at: inside(), n: int(1, 2) })
  else if (after < 0.6) ops.push({ k: 'del', s: 0, axis: 'row', at: inside(), n: 1 })
  else if (after < 0.7) ops.push({ k: 'sort', s: 0, a: [r1, 0, r2, COLS], keys: [{ col: src, ...(R() < 0.5 ? { desc: true } : {}) }] })
  else if (after < 0.8) ops.push({ k: 'undo' })
  else if (after < 0.9) ops.push({ k: 'clear', s: 0, a: [inside(), col, inside(), col], what: 'contents' })
  out.splice(int(0, out.length), 0, ...ops)
}

/**
 * Coverage scenarios (separate random stream: the rest of every sequence is unchanged), each with
 * its own probability:
 *  - criteria aggregates (SUMIFS / COUNTIFS / AVERAGEIFS / MAXIFS / MINIFS) and lookup search modes
 *    (XLOOKUP match / search modes, MATCH -1 / 1, XMATCH, approximate VLOOKUP);
 *  - 3D references (Sheet1:Sheet2!...);
 *  - a table with structured references;
 *  - formula runs around the group threshold (63 / 64 / 65 rows), then an edit / insert / delete / sort;
 *  - a long run crossing the 4096-row storage block (up to 4100 rows), and a sort across that boundary;
 *  - large sparse ranges (cells far down a column, whole-column and 30 000-row aggregates);
 *  - stateful fixtures: CF, DV, chart, sparklines, pivot, note, hyperlink and a CSE array exist
 *    before an insert / delete and its undo / redo.
 */
function injectCoverage(seed: number, out: Op[], ROWS: number, COLS: number): void {
  const R = rng((seed ^ 0xc0e2a) >>> 0)
  const int = (lo: number, hi: number) => lo + Math.floor(R() * (hi - lo + 1))
  const pick = <T>(xs: readonly T[]): T => xs[Math.floor(R() * xs.length)]
  const chance = (p: number) => R() < p
  const L = (c: number) => String.fromCharCode(65 + c)
  const at = (ops: Op[]) => out.splice(int(0, out.length), 0, ...ops)
  const rg = () => {
    const c = int(0, COLS), r1 = int(0, ROWS)
    return `${L(c)}${r1 + 1}:${L(c)}${r1 + int(2, 6)}`
  }
  const crit = () => pick([`">3"`, `"<5"`, `"a"`, `"<>"`, '2', `"=apple"`, `">=${int(0, 9)}"`])
  if (chance(0.25)) {
    const fns = [
      () => `=SUMIFS(${rg()},${rg()},${crit()})`,
      () => `=SUMIFS(${rg()},${rg()},${crit()},${rg()},${crit()})`,
      () => `=COUNTIFS(${rg()},${crit()},${rg()},${crit()})`,
      () => `=AVERAGEIFS(${rg()},${rg()},${crit()})`,
      () => `=MAXIFS(${rg()},${rg()},${crit()})`,
      () => `=MINIFS(${rg()},${rg()},${crit()})`,
      () => `=XLOOKUP(${int(0, 20)},${rg()},${rg()},"nf",${pick(['0', '-1', '1', '2'])},${pick(['1', '-1', '2', '-2'])})`,
      () => `=XMATCH(${int(0, 20)},${rg()},${pick(['0', '-1', '1'])},${pick(['1', '-1'])})`,
      () => `=MATCH(${int(0, 20)},${rg()},${pick(['1', '-1', '0'])})`,
      () => `=VLOOKUP(${int(0, 20)},${L(int(0, COLS))}1:${L(int(0, COLS) + 1)}${ROWS},2,TRUE)`
    ]
    const ops: Op[] = []
    for (let i = int(3, 6); i > 0; i--) ops.push({ k: 'set', s: 0, r: int(0, ROWS + 2), c: int(0, COLS + 1), v: pick(fns)() })
    for (let i = int(2, 6); i > 0; i--) ops.push({ k: 'set', s: 0, r: int(0, ROWS), c: int(0, COLS), v: pick([String(int(0, 12)), 'a', 'apple', 'B']) })
    at(ops)
  }
  if (chance(0.12)) {
    const ops: Op[] = [{ k: 'addSheet', name: 'Sheet2' }]
    for (let i = int(2, 5); i > 0; i--) ops.push({ k: 'set', s: int(0, 1), r: int(0, 4), c: int(0, 2), v: String(int(1, 9)) })
    ops.push({ k: 'set', s: 0, r: int(0, ROWS), c: COLS + 1, v: pick(['=SUM(Sheet1:Sheet2!A1:C5)', '=COUNT(Sheet1:Sheet2!A1:C5)', '=MAX(Sheet1:Sheet2!B2)', '=AVERAGE(Sheet1:Sheet2!A1:A5)']) })
    if (chance(0.5)) ops.push(pick<Op>([{ k: 'ins', s: 0, axis: 'row', at: int(0, 4), n: 1 }, { k: 'del', s: 1, axis: 'row', at: int(0, 4), n: 1 }, { k: 'moveSheet', s: 1, to: 0 }, { k: 'renameSheet', s: 1, name: 'Q1' }, { k: 'undo' }]))
    at(ops)
  }
  if (chance(0.12)) {
    const r1 = int(0, ROWS), c1 = int(0, Math.max(0, COLS - 2)), n = int(3, 6)
    const ops: Op[] = [
      { k: 'set', s: 0, r: r1, c: c1, v: 'Item' },
      { k: 'set', s: 0, r: r1, c: c1 + 1, v: 'Amt' },
      { k: 'set', s: 0, r: r1, c: c1 + 2, v: 'Qty' }
    ]
    for (let i = 1; i <= n; i++) ops.push({ k: 'set', s: 0, r: r1 + i, c: c1, v: pick(['a', 'b', 'apple']) }, { k: 'set', s: 0, r: r1 + i, c: c1 + 1, v: String(int(0, 20)) }, { k: 'set', s: 0, r: r1 + i, c: c1 + 2, v: String(int(0, 5)) })
    ops.push({ k: 'table', s: 0, a: [r1, c1, r1 + n, c1 + 2], name: 'T1' })
    for (let i = int(1, 3); i > 0; i--)
      ops.push({ k: 'set', s: 0, r: r1 + n + int(2, 4), c: int(0, COLS + 1), v: pick(['=SUM(T1[Amt])', '=COUNTIF(T1[Item],"a")', '=SUMIFS(T1[Amt],T1[Item],"apple")', '=INDEX(T1[Qty],2)', '=MAX(T1[[Amt]:[Qty]])', '=ROWS(T1[Item])']) })
    if (chance(0.6)) ops.push(pick<Op>([{ k: 'ins', s: 0, axis: 'row', at: r1 + int(1, n), n: 1 }, { k: 'del', s: 0, axis: 'row', at: r1 + int(1, n), n: 1 }, { k: 'set', s: 0, r: r1 + int(1, n), c: c1 + 1, v: String(int(0, 20)) }, { k: 'undo' }]))
    at(ops)
  }
  const run = (rows: number, src: number, col: number, start: number) => {
    const ops: Op[] = []
    for (let r = start; r < start + rows; r += Math.max(1, Math.floor(rows / 24))) ops.push({ k: 'set', s: 0, r, c: src, v: String(int(0, 20)) })
    ops.push({ k: 'set', s: 0, r: start, c: col, v: pick([`=${L(src)}${start + 1}*2`, `=SUM($${L(src)}$${start + 1}:${L(src)}${start + 1})`, `=${L(src)}${start + 1}+1`]) })
    ops.push({ k: 'fill', s: 0, a: [start, col, start + rows - 1, col], dir: 'down' })
    return ops
  }
  if (chance(0.08)) {
    const rows = pick([63, 64, 65]), src = int(0, 2), col = src + 1
    const ops = run(rows, src, col, 0)
    ops.push(pick<Op>([
      { k: 'set', s: 0, r: int(0, rows - 1), c: src, v: String(int(0, 20)) },
      { k: 'set', s: 0, r: int(0, rows - 1), c: col, v: '7' },
      { k: 'ins', s: 0, axis: 'row', at: int(1, rows - 1), n: 1 },
      { k: 'del', s: 0, axis: 'row', at: int(1, rows - 1), n: 1 },
      { k: 'sort', s: 0, a: [0, 0, rows - 1, col], keys: [{ col: src, desc: true }] },
      { k: 'undo' }
    ]))
    at(ops)
  }
  if (chance(0.005)) {
    const rows = int(4090, 4100), src = 0, col = 1
    const ops = run(rows, src, col, 0)
    ops.push(pick<Op>([
      { k: 'sort', s: 0, a: [4080, 0, rows - 1, col], keys: [{ col: src }] },
      { k: 'ins', s: 0, axis: 'row', at: 4095, n: 2 },
      { k: 'del', s: 0, axis: 'row', at: 4094, n: 3 },
      { k: 'set', s: 0, r: 4096, c: src, v: '99' }
    ]))
    if (chance(0.5)) ops.push({ k: 'undo' })
    at(ops)
  }
  if (chance(0.06)) {
    const ops: Op[] = []
    for (const r of [int(2000, 3000), int(8000, 9000), int(19000, 21000)]) ops.push({ k: 'set', s: 0, r, c: 0, v: String(int(1, 9)) })
    for (let i = int(1, 3); i > 0; i--) ops.push({ k: 'set', s: 0, r: int(0, ROWS), c: COLS + 1, v: pick(['=SUM(A:A)', '=COUNT(A1:A30000)', '=MATCH(5,A1:A30000,0)', '=SUMIF(A1:A30000,">2")', '=MAX(A2:A1048576)', '=COUNTIFS(A:A,">0")']) })
    if (chance(0.5)) ops.push(pick<Op>([{ k: 'ins', s: 0, axis: 'row', at: int(0, 5), n: 2 }, { k: 'del', s: 0, axis: 'row', at: int(0, 5), n: 1 }, { k: 'sort', s: 0, a: [0, 0, 30000, 0], keys: [{ col: 0 }] }]))
    at(ops)
  }
  if (chance(0.15)) {
    const r = int(1, ROWS), c = int(0, COLS)
    const ops: Op[] = [
      { k: 'cf', s: 0, a: [r, c, r + 2, c + 1], id: 'cfx', rule: 'expr', f: `${L(c)}${r + 1}>3` },
      { k: 'dv', s: 0, a: [r, c, r + 1, c], id: 'dvx', type: 'whole', f: ['0', '10'] },
      { k: 'chart', s: 0, id: 'chx', vals: `Sheet1!$${L(c)}$${r + 1}:$${L(c)}$${r + 4}`, at: [r, c + 2] },
      { k: 'spark', s: 0, data: `${L(c)}${r + 1}:${L(c + 1)}${r + 2}`, loc: [r, COLS + 1, r + 1, COLS + 1] },
      { k: 'comment', s: 0, r, c, text: 'note ' + int(0, 9) },
      { k: 'link', s: 0, r: r + 1, c, target: pick(['https://example.com', '#Sheet1!A1']) },
      { k: 'cse', s: 0, a: [r + 3, c, r + 4, c], f: `${L(c)}1:${L(c)}2*2` }
    ]
    if (chance(0.5)) ops.push({ k: 'set', s: 0, r: 0, c: 0, v: 'Region' }, { k: 'set', s: 0, r: 0, c: 1, v: 'Amt' }, { k: 'pivot', s: 0, a: [0, 0, ROWS, 1], ts: 0, at: [0, COLS + 3], rowField: 0, valField: 1 })
    const axis: Axis = chance(0.5) ? 'row' : 'col'
    ops.push({ k: chance(0.5) ? 'ins' : 'del', s: 0, axis, at: Math.max(0, (axis === 'row' ? r : c) + int(-1, 2)), n: int(1, 2) })
    ops.push({ k: 'undo' })
    if (chance(0.5)) ops.push({ k: 'redo' })
    at(ops)
  }
}
