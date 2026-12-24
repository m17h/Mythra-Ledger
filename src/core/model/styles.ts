import type { CellStyle, FontStyle, RichText } from './types'

/** `T` with every nested property read-only (styles are shared by every cell that uses them). */
export type DeepReadonly<T> = T extends (infer U)[] ? readonly DeepReadonly<U>[] : T extends object ? { readonly [K in keyof T]: DeepReadonly<T[K]> } : T
/** An interned style: deeply frozen, shared. Merge into a new style and intern it to change one. */
export type FrozenStyle = DeepReadonly<CellStyle>

/** Same formatting, whatever the order of the keys. */
export const sameFormat = (a: unknown, b: unknown): boolean => a === b || stableStringify(a ?? {}) === stableStringify(b ?? {})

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
  /** Some style carries rich text runs. While false, nothing has to look for them. */
  hasRich = false

  get(id: number | undefined): FrozenStyle {
    return (id !== undefined && this.styles[id]) || this.styles[0]
  }

  private blankId = -1
  /** What the look of Normal took the place of in `index`. */
  private hidden: [string, number | undefined] | null = null

  /**
   * The look of the Normal style (Workbook keeps it in step with `props.cellStyles`): what cells
   * without a style of their own show. Formatting without any property then is something else than
   * style 0, and gets an id like every other.
   */
  setNormal(style: DeepReadonly<CellStyle> | undefined): void {
    const clean = pruneStyle((style ?? {}) as CellStyle), key = stableStringify(clean)
    if (key === stableStringify(this.styles[0])) return
    if (this.hidden) {
      if (this.hidden[1] === undefined) this.index.delete(this.hidden[0])
      else this.index.set(...(this.hidden as [string, number]))
      this.hidden = null
    }
    this.styles[0] = deepFreeze(clean)
    if (this.explicitId >= 0) this.styles[this.explicitId] = this.styles[0]
    if (key === '{}') { this.index.set('{}', 0); return }
    if (this.blankId >= 0) this.index.set('{}', this.blankId)
    else this.index.delete('{}')
    this.hidden = [key, this.index.get(key)]
    this.index.set(key, 0)
  }

  intern(style: CellStyle): number {
    const clean = pruneStyle(style)
    const key = stableStringify(clean)
    const existing = this.index.get(key)
    if (existing !== undefined) return existing
    const id = this.styles.length
    this.styles.push(deepFreeze(clean))
    if (clean.rich) this.hasRich = true
    if (key === '{}') this.blankId = id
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
 * What excludes each other replaces each other (a font name and a theme font, a colour and a
 * gradient), and a change to the font reaches the runs of formatted text too, as in Excel.
 */
export function mergeStyle(base: FrozenStyle, patch: CellStyle): CellStyle {
  const out: Record<string, unknown> = { ...base }
  for (const [k, v] of Object.entries(patch)) {
    if (v === undefined) {
      delete out[k]
    } else if (typeof v === 'object' && v !== null && !Array.isArray(v) && k !== 'rich') {
      out[k] = mergePart(k, (out[k] ?? {}) as Record<string, unknown>, v as Record<string, unknown>)
    } else {
      out[k] = v
    }
  }
  const rich = out.rich as RichText | undefined
  if (rich && patch.font && !patch.rich) out.rich = { ...rich, runs: rich.runs.map((r) => (r.font ? { ...r, font: mergeFont(r.font, patch.font!) } : r)) }
  return out as CellStyle
}

function mergePart(kind: string, prev: Record<string, unknown>, patch: Record<string, unknown>): Record<string, unknown> {
  const merged: Record<string, unknown> = { ...prev }
  if (kind === 'font') {
    if (patch.name !== undefined) delete merged.scheme
    else if (patch.scheme !== undefined) delete merged.name
  } else if (kind === 'fill') {
    if (patch.gradient !== undefined) { delete merged.color; delete merged.pattern; delete merged.patternColor }
    else if ('color' in patch || 'pattern' in patch) delete merged.gradient
    // The fill colour of a patterned cell is what shows between the lines, and no colour is no fill at all.
    if ('color' in patch && !('pattern' in patch) && !('patternColor' in patch) && merged.pattern !== undefined && merged.pattern !== 'solid') {
      if (patch.color === undefined) return {}
      return { ...merged, patternColor: patch.color }
    }
  } else if (kind === 'border' && 'diagonal' in patch) { delete merged.diagonalUp; delete merged.diagonalDown }
  for (const [k, v] of Object.entries(patch)) {
    if (v === undefined) delete merged[k]
    else merged[k] = v
  }
  return merged
}

/** `patch` on a font, with the rules of `mergeStyle`; undefined values remove. */
export const mergeFont = (base: DeepReadonly<FontStyle> | undefined, patch: FontStyle): FontStyle =>
  mergePart('font', (base ?? {}) as Record<string, unknown>, patch as Record<string, unknown>) as FontStyle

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

export function stableStringify(v: unknown): string {
  if (v === null || typeof v !== 'object') return JSON.stringify(v)
  if (Array.isArray(v)) return `[${v.map(stableStringify).join(',')}]`
  const keys = Object.keys(v as object).sort()
  return `{${keys.map((k) => `${JSON.stringify(k)}:${stableStringify((v as Record<string, unknown>)[k])}`).join(',')}}`
}
