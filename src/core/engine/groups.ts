/**
 * Formula groups (Wave B step 4): a vertical run of formulas in one column that share a kernel
 * template and the same relative (R1C1) references is ONE graph vertex instead of one FNode per
 * cell. Members are the logical rows pos(top)..pos(bot); they are not FNodes (memory), their text
 * is rendered from the template, and they are evaluated in row order by the template's kernel over
 * a dirty member interval. Dependencies are registered as one rectangle per reference (the union of
 * the members' targets) with a row mapping back to members.
 *
 * The engine keeps groups only while nothing irregular touches them: an edit inside a group, a
 * band edit next to it, a sort or cut/paste over it splits it, materializing the members it can no
 * longer describe as ordinary FNodes.
 */
import type { RangeGroup, TarjanFields } from './depindex'
import type { Kernel } from './kernel'
import type { Node } from './parser'
import type { RefInfo } from './tokenizer'

/** One reference of a group's template, in source order. */
export interface GroupRef {
  /** The anchor-time reference of the first member (flags, kind). */
  info: RefInfo
  /** Row endpoints: relative offset from the member row, or a fixed row id when absolute. */
  rel1: boolean
  rel2: boolean
  d1: number
  d2: number
  /** Column endpoints: column ids (the same for every member of one column). */
  c1: number
  c2: number
  /** Sheet state the reference points at (null: the group's own sheet; only absolute references). */
  target: unknown | null
  /** Registered dependency rectangle (null for reads of the group's own column above itself). */
  rg: RangeGroup<unknown> | null
}

export class FGroup implements TarjanFields {
  tPass = 0
  tIdx = 0
  tLow = 0
  tOn = false
  tSelf = 0
  /** Dirty member rows (logical, inclusive); lo > hi: clean. */
  lo = 1
  hi = 0
  computing = false
  removed = false
  /** Recalculation pass in which the topological loop evaluated the group (see readCell: pending). */
  ordPass = 0
  /** A chain evaluated on demand ahead of its turn: the pass and the last member done. */
  pullPass = 0
  pullTo = -1
  /** Members read the group's own column above themselves (a chain): a change runs to the end. */
  selfDown = false
  /** Numeric vector kernel of the template (undefined: not looked up yet; null: none). */
  vk: import('./kernel').VKernel | null | undefined = undefined
  /**
   * Member memo plan (see memoInputs): indexes of the references that vary per member (one
   * relative cell each); undefined: not worked out yet; null: the template is not memoisable.
   */
  memo: number[] | null | undefined = undefined
  /** Sheet id per reference to another sheet (kernel environment), built on first use. */
  sheetIds: (string | undefined)[] | null = null
  /** Cached member renderer and the token it was built at. */
  renderer: ((row: number) => string | null) | null = null
  renderTok = -1
  constructor(
    /** SheetState of the group (typed loosely to avoid a cycle with engine.ts). */
    public ss: { id: string; sheet: { rows: { pos(id: number): number; id(r: number): number }; cols: { pos(id: number): number } } },
    /** Column id. */
    readonly cid: number,
    /** Row ids of the first and last member. */
    public top: number,
    public bot: number,
    readonly template: Node,
    readonly kernel: Kernel | null,
    /** Anchor text of the first member and its row (rendering / splitting start from it). */
    readonly refs: GroupRef[],
    /** The literal text pieces around the references (pieces.length === refs.length + 1). */
    readonly pieces: string[]
  ) {}

  get row1(): number {
    return this.ss.sheet.rows.pos(this.top)
  }
  get row2(): number {
    return this.ss.sheet.rows.pos(this.bot)
  }
  get col(): number {
    return this.ss.sheet.cols.pos(this.cid)
  }
  get size(): number {
    return this.row2 - this.row1 + 1
  }
  /** Mark member rows [a, b] dirty (clipped to the group). */
  mark(a: number, b: number): void {
    const r1 = this.row1
    const r2 = this.row2
    if (a < r1) a = r1
    if (b > r2) b = r2
    if (a > b) return
    if (this.lo > this.hi) {
      this.lo = a
      this.hi = b
    } else {
      if (a < this.lo) this.lo = a
      if (b > this.hi) this.hi = b
    }
  }
  markAll(): void {
    this.lo = this.row1
    this.hi = this.row2
  }
  get dirty(): boolean {
    return this.lo <= this.hi
  }
}

/**
 * Functions whose result depends only on the VALUES of their arguments (never on a reference's
 * address, its formula, hidden rows, the clock or randomness), so a member's result is a function
 * of the values its references read.
 */
const VALUE_ONLY = new Set([
  'IF', 'IFS', 'IFERROR', 'IFNA', 'AND', 'OR', 'NOT', 'XOR', 'SWITCH', 'TRUE', 'FALSE',
  'VLOOKUP', 'HLOOKUP', 'XLOOKUP', 'LOOKUP', 'MATCH', 'XMATCH', 'INDEX',
  'SUMIF', 'SUMIFS', 'COUNTIF', 'COUNTIFS', 'AVERAGEIF', 'AVERAGEIFS', 'MAXIFS', 'MINIFS',
  'SUM', 'SUMPRODUCT', 'MIN', 'MAX', 'AVERAGE', 'COUNT', 'COUNTA', 'COUNTBLANK', 'PRODUCT',
  'ROUND', 'ROUNDUP', 'ROUNDDOWN', 'INT', 'TRUNC', 'ABS', 'SIGN', 'MOD', 'POWER', 'SQRT', 'EXP', 'LN', 'LOG', 'LOG10',
  'CEILING', 'FLOOR', 'CEILING.MATH', 'FLOOR.MATH', 'MROUND', 'QUOTIENT',
  'LEN', 'LEFT', 'RIGHT', 'MID', 'UPPER', 'LOWER', 'PROPER', 'TRIM', 'CONCAT', 'CONCATENATE', 'TEXTJOIN',
  'TEXT', 'VALUE', 'SUBSTITUTE', 'REPLACE', 'FIND', 'SEARCH', 'EXACT', 'REPT',
  'ISNUMBER', 'ISTEXT', 'ISNONTEXT', 'ISBLANK', 'ISERROR', 'ISERR', 'ISNA', 'ISLOGICAL', 'ISEVEN', 'ISODD', 'N', 'T',
  'DATE', 'YEAR', 'MONTH', 'DAY', 'WEEKDAY', 'EOMONTH', 'EDATE', 'DATEDIF', 'HOUR', 'MINUTE', 'SECOND', 'TIME'
])

const memoTemplates = new WeakMap<Node, boolean>()

/** Whether a group template uses only literals, references, operators and VALUE_ONLY functions. */
export function memoisableTemplate(t: Node): boolean {
  let ok = memoTemplates.get(t)
  if (ok === undefined) memoTemplates.set(t, (ok = walkValueOnly(t)))
  return ok
}

function walkValueOnly(n: Node): boolean {
  switch (n.type) {
    case 'num':
    case 'str':
    case 'bool':
    case 'err':
    case 'missing':
    case 'array':
      return true
    case 'ref':
      return !n.ref.trim && (n.ref.kind === 'cell' || n.ref.kind === 'range')
    case 'unary':
      return n.op !== '@' && walkValueOnly(n.arg)
    case 'postfix':
      return walkValueOnly(n.arg)
    case 'bin':
      // range-building operators make references from values: not value-only
      return n.op !== ':' && n.op !== ' ' && walkValueOnly(n.left) && walkValueOnly(n.right)
    case 'func':
      return VALUE_ONLY.has(n.name) && n.args.every(walkValueOnly)
    default:
      return false
  }
}
