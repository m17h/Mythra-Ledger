/**
 * Evaluate Formula: works through a formula one sub-expression at a time, in the order Excel does.
 * Values always come from the formula's own text (never from the text shown in between), so the last
 * step equals the cell. The state is plain data: it travels between the document host and the dialog.
 */
import { showLinks, type WorkbookLink } from '../links'
import { isFormulaHidden } from '../model/protection'
import { formatAddress, quoteSheetName, type CellAddress } from '../model/address'
import { isError, type CellValue } from '../model/types'
import type { Workbook } from '../model/workbook'
import { getFunction, kindAt } from '../engine/functions/registry'
import { tryParse, type FormulaNode } from '../engine'
import { numberToText } from '../engine/values'

export interface EvalFrame {
  sheetId: string
  row: number
  col: number
  /** "Sheet1!$A$1" */
  reference: string
  /** Formula without "=", or null for a constant. */
  formula: string | null
  /** Evaluated parts of the formula (outermost only), in text order. */
  done: { s: number; e: number; text: string }[]
  /** The part the next Evaluate works out. */
  next: { s: number; e: number; stepInto: boolean } | null
  /** Start of the part evaluated last (shown in italics). */
  last?: number
  /** The value, once everything is evaluated (or for a constant). */
  result?: string
}
export interface EvalState {
  /** The formula asked about first, then the cells stepped into. */
  frames: EvalFrame[]
}

const MAX_ITEMS = 100

export function valueText(v: CellValue | CellValue[][]): string {
  if (Array.isArray(v)) {
    let n = 0
    const rows: string[] = []
    for (const row of v) {
      if (n >= MAX_ITEMS) break
      rows.push(row.slice(0, MAX_ITEMS - n).map(valueText).join(',') + (row.length > MAX_ITEMS - n ? ',…' : ''))
      n += row.length
    }
    return `{${rows.join(';')}${rows.length < v.length ? ';…' : ''}}`
  }
  if (v === null) return '""'
  if (typeof v === 'string') return `"${v.replace(/"/g, '""')}"`
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE'
  if (isError(v)) return v.code
  return numberToText(v)
}

const LITERAL = new Set<FormulaNode['type']>(['num', 'str', 'bool', 'err', 'array', 'missing'])
const isReference = (n: FormulaNode) => n.type === 'ref' || n.type === 'struct' || n.type === 'spill' || (n.type === 'bin' && (n.op === ':' || n.op === ' ')) || n.type === 'union'

class Stepper {
  private readonly at: CellAddress
  constructor(private readonly wb: Workbook, private readonly f: EvalFrame) {
    this.at = { row: f.row, col: f.col }
  }

  value(n: FormulaNode): CellValue | CellValue[][] {
    return this.wb.engine?.evaluate(this.f.formula!.slice(n.s, n.e), this.f.sheetId, this.at) ?? null
  }
  private first(n: FormulaNode): CellValue {
    const v = this.value(n)
    return Array.isArray(v) ? (v[0]?.[0] ?? null) : v
  }
  private isDone(n: FormulaNode): boolean {
    return this.f.done.some((d) => d.s <= n.s && d.e >= n.e)
  }
  /** The next part to evaluate inside `n` (itself last); null when it is done. `asReference`: the caller takes the reference itself. */
  next(n: FormulaNode, asReference = false): FormulaNode | null {
    if (LITERAL.has(n.type) || this.isDone(n)) return null
    if (isReference(n)) return asReference ? null : n
    const inside = (list: FormulaNode[]) => {
      for (const a of list) {
        const x = this.next(a)
        if (x) return x
      }
      return n
    }
    switch (n.type) {
      case 'unary':
      case 'postfix': return inside([n.arg])
      case 'bin': return inside([n.left, n.right])
      case 'func': return this.nextArgument(n) ?? n
      default: return n
    }
  }
  private nextArgument(n: Extract<FormulaNode, { type: 'func' }>): FormulaNode | null {
    const { args } = n
    const chain = (list: (FormulaNode | undefined)[]) => {
      for (const a of list) {
        const x = a && this.next(a)
        if (x) return x
      }
      return null
    }
    switch (n.name) {
      // Only the branch that is taken gets evaluated.
      case 'IF': {
        const test = args[0] && this.next(args[0])
        if (test) return test
        const c = args[0] ? this.first(args[0]) : null
        if (isError(c)) return null
        return chain([c === true || (typeof c === 'number' && c !== 0) || (typeof c === 'string' && c.toUpperCase() === 'TRUE') ? args[1] : args[2]])
      }
      case 'IFERROR':
      case 'IFNA': {
        const x = args[0] && this.next(args[0])
        if (x) return x
        const v = args[0] ? this.first(args[0]) : null
        return isError(v) && (n.name === 'IFERROR' || v.code === '#N/A') ? chain([args[1]]) : null
      }
      case 'CHOOSE': {
        const x = args[0] && this.next(args[0])
        if (x) return x
        const i = args[0] ? this.first(args[0]) : null
        return typeof i === 'number' ? chain([args[Math.trunc(i)]]) : null
      }
      case 'IFS': {
        for (let i = 0; i + 1 < args.length; i += 2) {
          const x = this.next(args[i])
          if (x) return x
          const c = this.first(args[i])
          if (isError(c)) return null
          if (c === true || (typeof c === 'number' && c !== 0)) return chain([args[i + 1]])
        }
        return null
      }
    }
    const def = getFunction(n.name)
    // Functions with their own rules (LET, LAMBDA, MAP, ...) bind names: they are worked out in one go.
    if (!def || def.kinds.includes('l') || args.some((a) => a.type === 'func' && a.name === 'LAMBDA')) return null
    for (const [i, a] of args.entries()) {
      const kind = kindAt(def, i)
      const x = this.next(a, kind === 'a' || kind === 'r' || !!def.refOnly)
      if (x) return x
    }
    return null
  }
}

function refresh(wb: Workbook, f: EvalFrame): EvalFrame {
  if (f.formula === null || f.result !== undefined) return { ...f, next: null }
  const { ast } = tryParse(f.formula)
  const n = ast && new Stepper(wb, f).next(ast)
  return { ...f, next: n ? { s: n.s, e: n.e, stepInto: !!intoCell(wb, f, n) } : null }
}

/** The one cell a reference or name stands for (Step In). */
function intoCell(wb: Workbook, f: EvalFrame, n: FormulaNode): { sheetId: string; row: number; col: number } | null {
  let node = n
  if (n.type === 'name') {
    const def = wb.names.find((x) => x.name.toUpperCase() === n.upper && x.scopeSheetId === f.sheetId) ?? wb.names.find((x) => x.name.toUpperCase() === n.upper && !x.scopeSheetId)
    const ast = def && tryParse(def.formula).ast
    if (!ast) return null
    node = ast
  }
  if (node.type !== 'ref' || node.ref.kind !== 'cell' || node.ref.sheet2) return null
  const sheet = node.ref.sheet === undefined ? wb.getSheet(f.sheetId) : wb.getSheetByName(node.ref.sheet)
  return sheet ? { sheetId: sheet.id, row: node.ref.r1, col: node.ref.c1 } : null
}

function frame(wb: Workbook, sheetId: string, row: number, col: number): EvalFrame {
  const sheet = wb.getSheet(sheetId)!
  const cell = sheet.getCell(row, col), hidden = isFormulaHidden(wb, sheet, row, col)
  const f: EvalFrame = { sheetId, row, col, reference: `${quoteSheetName(sheet.name)}!${formatAddress({ row, col }, true, true)}`, formula: hidden ? null : cell?.formula ?? null, done: [], next: null }
  return hidden || cell?.formula === undefined ? { ...f, result: valueText(cell?.value ?? null) } : refresh(wb, f)
}

/** Start with the formula of a cell; null when it has none. */
export function evaluateStart(wb: Workbook, sheetId: string, row: number, col: number): EvalState | null {
  const sheet = wb.getSheet(sheetId)
  if (sheet?.getCell(row, col)?.formula === undefined || isFormulaHidden(wb, sheet, row, col)) return null
  return { frames: [frame(wb, sheetId, row, col)] }
}

const top = (s: EvalState) => s.frames[s.frames.length - 1]
const withTop = (s: EvalState, f: EvalFrame): EvalState => ({ frames: [...s.frames.slice(0, -1), f] })

/** Evaluate the underlined part. */
export function evaluateNext(wb: Workbook, s: EvalState): EvalState {
  const f = top(s)
  if (!f.next || f.formula === null) return s
  const { ast } = tryParse(f.formula)
  if (!ast) return s
  const { s: from, e: to } = f.next
  const cell = wb.getSheet(f.sheetId)?.getCell(f.row, f.col)
  // The whole formula: exactly what the cell holds (its own arrays, spills and random numbers).
  const whole = from <= ast.s && to >= ast.e
  const v = whole && !cell?.arrayRange && cell?.formula === f.formula && !isSpill(wb, f) ? (cell.value ?? 0) : (wb.engine?.evaluate(f.formula.slice(from, to), f.sheetId, f) ?? null)
  const text = valueText(v)
  const done = [...f.done.filter((d) => d.s < from || d.e > to), { s: from, e: to, text }].sort((a, b) => a.s - b.s)
  return withTop(s, refresh(wb, { ...f, done, last: from, ...(whole ? { result: text } : {}) }))
}
const isSpill = (wb: Workbook, f: EvalFrame) => Array.isArray(wb.engine?.evaluate(f.formula!, f.sheetId, f))

/** Step In: show the formula (or the constant) of the underlined reference. */
export function evaluateStepIn(wb: Workbook, s: EvalState): EvalState {
  const f = top(s)
  const { ast } = f.formula === null ? {} : tryParse(f.formula)
  if (!f.next?.stepInto || !ast) return s
  const n = new Stepper(wb, f).next(ast)
  const to = n && intoCell(wb, f, n)
  return to && s.frames.length < 64 ? { frames: [...s.frames, frame(wb, to.sheetId, to.row, to.col)] } : s
}

/** Step Out: back to the formula that refers to this cell, with its value filled in. */
export function evaluateStepOut(wb: Workbook, s: EvalState): EvalState {
  return s.frames.length > 1 ? evaluateNext(wb, { frames: s.frames.slice(0, -1) }) : s
}

/** The text of a frame in pieces: what comes next is underlined, what came last is in italics. */
export function framePieces(f: EvalFrame, links?: readonly WorkbookLink[]): { text: string; kind: 'plain' | 'next' | 'last' }[] {
  if (f.formula === null || f.result !== undefined) return [{ text: f.result ?? '', kind: 'last' }]
  const out: { text: string; kind: 'plain' | 'next' | 'last' }[] = []
  const put = (text: string, kind: 'plain' | 'next' | 'last') => {
    const prev = out[out.length - 1]
    if (!text) return
    if (prev?.kind === kind) prev.text += text
    else out.push({ text, kind })
  }
  const kindAtPos = (i: number) => (f.next && i >= f.next.s && i < f.next.e ? 'next' as const : 'plain' as const)
  let i = 0
  const plain = (to: number) => {
    while (i < to) {
      const k = kindAtPos(i)
      let j = i + 1
      while (j < to && kindAtPos(j) === k) j++
      put(showLinks(links, f.formula!.slice(i, j)), k)
      i = j
    }
  }
  for (const d of f.done) {
    plain(d.s)
    const k = kindAtPos(d.s)
    put(d.text, k === 'plain' && d.s === f.last ? 'last' : k)
    i = d.e
  }
  plain(f.formula.length)
  return out
}
