/**
 * Load hints left by importers on a freshly loaded workbook, consumed by the engine's next rebuild
 * entry point (createEngine, or a public rebuild() / rebuildAsync() of an attached engine).
 * Kept apart from index.ts so engine.ts can consume them without an import cycle.
 */
import type { Workbook } from '../model/workbook'
import type { BuildProgress } from './engine'

/** How the first rebuild of a freshly loaded workbook may treat the cached values in the file. */
export interface LoadHint {
  /**
   * The file's cached formula values can be trusted (Cellar-written, or the file does not ask for
   * fullCalcOnLoad): recalculate only volatile formulas, formulas with no cached value and their
   * dependents. Otherwise everything is recalculated.
   */
  trustCachedValues: boolean
  /**
   * Build the graph in slices (rebuildAsync) instead of blocking: createEngine returns at once,
   * cells show their stored values, `engine.whenReady` resolves when done.
   */
  cooperative?: boolean
  /** Progress of a cooperative build. */
  onProgress?: (p: BuildProgress) => void
}

const loadHints = new WeakMap<Workbook, LoadHint>()

/**
 * Called by importers on the workbook they return: the engine's next rebuild entry point
 * (createEngine, or rebuild() / rebuildAsync() of an attached engine) uses the hint, once.
 * Explicit rebuild options win over the hint (it is consumed either way).
 */
export function setLoadHint(wb: Workbook, hint: LoadHint): void {
  loadHints.set(wb, hint)
}

/** The pending load hint of a workbook, consumed (one rebuild only). */
export function takeLoadHint(wb: Workbook): LoadHint | undefined {
  const h = loadHints.get(wb)
  loadHints.delete(wb)
  return h
}

export interface PendingGroupHint {
  sheetId: string
  anchor: { row: number; col: number }
  range: { start: { row: number; col: number }; end: { row: number; col: number } }
  formula: string
}
const groupHints = new WeakMap<Workbook, PendingGroupHint[]>()

/**
 * Called by importers for each xlsx shared formula (master cell `anchor`, its `ref` range, the
 * master's model formula): the engine's next rebuild entry point gets it as
 * FormulaEngine.addFormulaGroupHint first. Cells still carry their expanded text.
 */
export function addLoadFormulaGroupHint(wb: Workbook, sheetId: string, anchor: PendingGroupHint['anchor'], range: PendingGroupHint['range'], formula: string): void {
  let list = groupHints.get(wb)
  if (!list) groupHints.set(wb, (list = []))
  list.push({ sheetId, anchor, range, formula })
}

/** The pending group hints of a workbook, consumed. */
export function takeGroupHints(wb: Workbook): PendingGroupHint[] | undefined {
  const l = groupHints.get(wb)
  groupHints.delete(wb)
  return l
}
