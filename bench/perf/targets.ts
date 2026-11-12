/**
 * Targets from docs/PERFORMANCE_PLAN.md ("Targets (200k × 20, 800k formulas)"). Keyed by the
 * operation ids used in perf.bench.test.ts. `metric` says which measured number is compared.
 * Operations without an entry are reported without a verdict.
 */
export interface Target {
  limit: number
  unit: 'ms' | 'MB'
  metric: 'ms' | 'engineMs' | 'heapMB'
  /** Plan wording. */
  plan: string
}

const row = (plan: string): Target => ({ limit: 10, unit: 'ms', metric: 'ms', plan })

export const TARGETS: Record<string, Target> = {
  'insert row top': row('Insert / delete row, and their undo ≤ 10 ms'),
  'insert row top: undo': row('Insert / delete row, and their undo ≤ 10 ms'),
  'insert row top: redo': row('Insert / delete row, and their undo ≤ 10 ms'),
  'insert row middle': row('Insert / delete row, and their undo ≤ 10 ms'),
  'insert row middle: undo': row('Insert / delete row, and their undo ≤ 10 ms'),
  'insert row middle: redo': row('Insert / delete row, and their undo ≤ 10 ms'),
  'delete row top': row('Insert / delete row, and their undo ≤ 10 ms'),
  'delete row top: undo': row('Insert / delete row, and their undo ≤ 10 ms'),
  'delete row top: redo': row('Insert / delete row, and their undo ≤ 10 ms'),
  'delete row middle': row('Insert / delete row, and their undo ≤ 10 ms'),
  'delete row middle: undo': row('Insert / delete row, and their undo ≤ 10 ms'),
  'delete row middle: redo': row('Insert / delete row, and their undo ≤ 10 ms'),
  'edit feeding the chain': { limit: 15, unit: 'ms', metric: 'engineMs', plan: 'Edit feeding a 200k chain ≤ 15 ms engine time' },
  'type value + Enter (mid-sheet data cell)': { limit: 16, unit: 'ms', metric: 'ms', plan: 'Input within one frame (typing + Enter ≤ 16 ms)' },
  'type value + Enter (cell without dependents)': { limit: 16, unit: 'ms', metric: 'ms', plan: 'Input within one frame (typing + Enter ≤ 16 ms)' },
  'full recalc': { limit: 50, unit: 'ms', metric: 'ms', plan: 'Full recalc ≤ 50 ms' },
  'sort all rows': { limit: 300, unit: 'ms', metric: 'ms', plan: 'Sort 200k × 20 ≤ 300 ms' },
  'xlsx import + engine': { limit: 4000, unit: 'ms', metric: 'ms', plan: 'Open fully loaded ≤ 4 s' },
  'xlsx export': { limit: 2000, unit: 'ms', metric: 'ms', plan: 'Save in background ≤ 2 s' },
  'memory model+engine': { limit: 200, unit: 'MB', metric: 'heapMB', plan: 'Memory (model + engine) ≤ 200 MB' }
}
