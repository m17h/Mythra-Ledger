import type { CellStyle } from './types'

/**
 * Interned style table. Style id 0 is always the default (empty) style.
 * Styles are immutable once interned: to change a cell's style, compute a new
 * merged style and intern it to get a new id.
 */
export class StyleTable {
  private styles: CellStyle[] = [{}]
  private index = new Map<string, number>([['{}', 0]])

  get(id: number | undefined): CellStyle {
    return (id !== undefined && this.styles[id]) || this.styles[0]
  }

  intern(style: CellStyle): number {
    const clean = pruneStyle(style)
    const key = stableStringify(clean)
    const existing = this.index.get(key)
    if (existing !== undefined) return existing
    const id = this.styles.length
    this.styles.push(Object.freeze(clean) as CellStyle)
    this.index.set(key, id)
    return id
  }

  /** Merge a partial style patch onto an existing style id, returning the new id. */
  apply(baseId: number | undefined, patch: CellStyle): number {
    return this.intern(mergeStyle(this.get(baseId), patch))
  }

  all(): readonly CellStyle[] {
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
export function mergeStyle(base: CellStyle, patch: CellStyle): CellStyle {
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
