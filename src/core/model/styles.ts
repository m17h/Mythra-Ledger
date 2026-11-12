import type { CellStyle } from './types'

/** `T` with every nested property read-only (styles are shared by every cell that uses them). */
export type DeepReadonly<T> = T extends (infer U)[] ? readonly DeepReadonly<U>[] : T extends object ? { readonly [K in keyof T]: DeepReadonly<T[K]> } : T
/** An interned style: deeply frozen, shared. Merge into a new style and intern it to change one. */
export type FrozenStyle = DeepReadonly<CellStyle>

/** Freeze `o` and everything inside it; returns it. */
export function deepFreeze<T>(o: T): DeepReadonly<T> {
  if (o !== null && typeof o === 'object' && !Object.isFrozen(o)) {
    Object.freeze(o)
    for (const v of Object.values(o as object)) deepFreeze(v)
  }
  return o as DeepReadonly<T>
}

/**
 * Interned style table. Style id 0 is always the default (empty) style.
 * Styles are immutable once interned (deeply frozen, including the default and the explicit-
 * default sentinel): to change a cell's style, compute a new merged style and intern it.
 */
export class StyleTable {
  private styles: FrozenStyle[] = [deepFreeze({})]
  private index = new Map<string, number>([['{}', 0]])

  get(id: number | undefined): FrozenStyle {
    return (id !== undefined && this.styles[id]) || this.styles[0]
  }

  intern(style: CellStyle): number {
    const clean = pruneStyle(style)
    const key = stableStringify(clean)
    const existing = this.index.get(key)
    if (existing !== undefined) return existing
    const id = this.styles.length
    this.styles.push(deepFreeze(clean))
    this.index.set(key, id)
    return id
  }

  private explicitId = -1

  /**
   * Id of the "explicit default" (Normal) cell style: the default formatting, but set ON the cell.
   * Unlike id 0 (no cell style), it overrides the row and column styles, like Excel's s="0" on a
   * cell inside a formatted column. intern() never returns it; created on first use.
   */
  explicitDefault(): number {
    if (this.explicitId < 0) {
      this.explicitId = this.styles.length
      this.styles.push(this.styles[0])
    }
    return this.explicitId
  }

  /** True for the explicit-default id (see explicitDefault). */
  isExplicitDefault(id: number | undefined): boolean {
    return id !== undefined && id === this.explicitId
  }

  /** Merge a partial style patch onto an existing style id, returning the new id. */
  apply(baseId: number | undefined, patch: CellStyle): number {
    return this.intern(mergeStyle(this.get(baseId), patch))
  }

  all(): readonly FrozenStyle[] {
    return this.styles
  }

  get size(): number {
    return this.styles.length
  }
}

/**
 * Deep-merge `patch` onto `base`. A key explicitly set to `undefined` in the
 * patch removes that property (e.g. `{ fill: { color: undefined } }` clears fill).
 */
export function mergeStyle(base: FrozenStyle, patch: CellStyle): CellStyle {
  const out: Record<string, unknown> = { ...base }
  for (const [k, v] of Object.entries(patch)) {
    if (v === undefined) {
      delete out[k]
    } else if (typeof v === 'object' && v !== null && !Array.isArray(v)) {
      const prev = (out[k] ?? {}) as Record<string, unknown>
      const merged: Record<string, unknown> = { ...prev }
      for (const [k2, v2] of Object.entries(v)) {
        if (v2 === undefined) delete merged[k2]
        else merged[k2] = v2
      }
      out[k] = merged
    } else {
      out[k] = v
    }
  }
  return out as CellStyle
}

function pruneStyle(style: CellStyle): CellStyle {
  const out: Record<string, unknown> = {}
  for (const [k, v] of Object.entries(style)) {
    if (v === undefined || v === null) continue
    if (typeof v === 'object' && !Array.isArray(v)) {
      const inner = pruneStyle(v as CellStyle) as Record<string, unknown>
      if (Object.keys(inner).length) out[k] = inner
    } else if (!(k === 'numberFormat' && v === 'General')) {
      out[k] = v
    }
  }
  return out as CellStyle
}

function stableStringify(v: unknown): string {
  if (v === null || typeof v !== 'object') return JSON.stringify(v)
  if (Array.isArray(v)) return `[${v.map(stableStringify).join(',')}]`
  const keys = Object.keys(v as object).sort()
  return `{${keys.map((k) => `${JSON.stringify(k)}:${stableStringify((v as Record<string, unknown>)[k])}`).join(',')}}`
}
