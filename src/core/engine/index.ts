/**
 * Formula engine entry point. OWNED BY: engine agent.
 *
 * Public API
 *  - createEngine(wb)            attach a FormulaEngine to a workbook (wb.engine) and run a full rebuild
 *  - getEngine(wb)               the attached FormulaEngine (with the extra UI/Claude methods), if any
 *  - listFunctions()             metadata for autocomplete / Insert Function
 *  - tokenize(formula)           tokens with offsets + parsed references (formula-bar colouring)
 *  - parseFormula / tryParse     AST access
 *  - formulaReferences(formula)  just the reference tokens (for range highlighting)
 */
import type { Workbook } from '../model/workbook'
import { FormulaEngine, type BuildProgress, type EngineOptions } from './engine'
import { allFunctions } from './functions/registry'
import { tokenize, type Token } from './tokenizer'
import './functions'

export { FormulaEngine, setFormulaGroups, GROUPS_DEFAULT } from './engine'
export type { EngineOptions, CellRef, PrecedentRef, BuildProgress } from './engine'
export { tokenize, formatRefInfo, colLetters } from './tokenizer'
export type { Token, TokenType, RefInfo } from './tokenizer'
export { parseFormula, tryParse, FormulaSyntaxError, normalizeFunctionName } from './parser'
export type { Node as FormulaNode, StructSpec } from './parser'
export { adjustFormulaText, translateFormulaText } from './adjust'
export { numberToText, parseNumber } from './values'
export { Substitution } from './whatif'
export { functionArgs, argAt, type ArgInfo } from './functionDocs'

export { setLoadHint, takeLoadHint, addLoadFormulaGroupHint, type LoadHint } from './loadhints'

export function createEngine(wb: Workbook, options?: EngineOptions): FormulaEngine {
  const engine = new FormulaEngine(wb, options)
  wb.engine = engine
  // the first rebuild consumes the importer's load and group hints (see loadhints.ts)
  engine.rebuild()
  return engine
}

/** The FormulaEngine attached to a workbook (null if none or a foreign engine). */
export function getEngine(wb: Workbook): FormulaEngine | null {
  return wb.engine instanceof FormulaEngine ? wb.engine : null
}

export interface FunctionInfo {
  name: string
  /** e.g. "SUM(number1, [number2], ...)" */
  signature: string
  description: string
  category: string
  /** Minimum / maximum argument counts. */
  minArgs: number
  maxArgs: number
  volatile: boolean
}

let fnCache: FunctionInfo[] | null = null

/** Metadata for formula autocomplete / function wizard, sorted by name. */
export function listFunctions(): FunctionInfo[] {
  if (!fnCache) {
    fnCache = allFunctions()
      .filter((d) => d.name !== 'TABLE' && d.name !== '_FV') // nobody types them: What-If Analysis > Data Table and =A1.Field make them
      .map((d) => ({
        name: d.name,
        signature: d.signature,
        description: d.description,
        category: d.category,
        minArgs: d.min,
        maxArgs: d.max,
        volatile: !!d.volatile
      }))
      .sort((a, b) => a.name.localeCompare(b.name))
  }
  return fnCache
}

/** Reference tokens of a formula (for highlighting referenced ranges while editing). */
export function formulaReferences(formula: string): Token[] {
  const f = formula.startsWith('=') ? formula.slice(1) : formula
  return tokenize(f).filter((t) => t.type === 'ref')
}
