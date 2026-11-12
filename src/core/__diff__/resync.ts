/**
 * Resync: rebuild a fresh workbook for an implementation from another workbook's USER state
 * (sheets, literal values, formulas, styles, sizes, hidden lines, row/col styles, comments, links,
 * sheet props, names, workbook props) through the public API, then attach a fresh engine.
 *
 * Used by the lockstep runner after a sequence has legitimately diverged because of a known
 * reference bug (excused values got copied into literal cells by paste-values, duplicate sheet,
 * fill, sort, …): both cores are rebuilt from the live state and comparison continues, so the rest
 * of the sequence is still checked. Spill children and formula results are NOT copied — the
 * engines recompute them. Undo history starts empty.
 */
import type { Impl, WB } from './impl'
import type { CellData, CellStyle } from '../model'

function remapIds<T>(value: T, ids: Map<string, string>): T {
  const walk = (v: unknown): unknown => {
    if (typeof v === 'string') return ids.get(v) ?? v
    if (Array.isArray(v)) return v.map(walk)
    if (v && typeof v === 'object') {
      const out: Record<string, unknown> = {}
      for (const [k, x] of Object.entries(v)) out[k] = walk(x)
      return out
    }
    return v
  }
  return walk(value) as T
}

/** A default-equivalent style v1 does not prune (snapshot.ts normalises it to {}). */
export const DEFAULT_MARKER: CellStyle = { alignment: { horizontal: 'general' } } as CellStyle

export function cloneWorkbook(src: WB, impl: Impl): WB {
  const wb = new impl.Workbook({ empty: true })
  const ids = new Map<string, string>()
  // Live's explicit-default style (Normal set ON the cell: it overrides row / column styles) has no
  // v1 equivalent: v1 prunes {} to id 0. The reference gets DEFAULT_MARKER, a style that is the
  // default in every respect but is not pruned, so the cell keeps overriding its line style there.
  const srcStyles = src.styles as { isExplicitDefault?: (id: number | undefined) => boolean }
  const dstStyles = wb.styles as { explicitDefault?: () => number }
  const style = (id: number | undefined) => {
    if (!id) return undefined
    if (srcStyles.isExplicitDefault?.(id)) return dstStyles.explicitDefault ? dstStyles.explicitDefault() : wb.styles.intern(structuredClone(DEFAULT_MARKER))
    return wb.styles.intern(structuredClone(src.styles.get(id)) as CellStyle)
  }
  wb.withoutHistory(() => {
    src.sheets.forEach((s, i) => ids.set(s.id, impl.cmd.addSheet(wb, s.name, i).id))
    for (const s of src.sheets) {
      const id = ids.get(s.id)!
      // Line styles first: setting one restyles the existing cells of that row / column.
      for (const [k, v] of s.rowStyles) wb.setRowStyle(id, k, style(v))
      for (const [k, v] of s.colStyles) wb.setColStyle(id, k, style(v))
      for (const key of [...s.cells.keys()].sort((a, b) => a - b)) {
        const c = s.cells.get(key)!
        if (c.spillParent && c.formula === undefined) {
          // A spill child's own formatting survives (a style-only cell does not block the spill).
          const st = style(c.styleId)
          if (st) wb.setCell(id, Math.floor(key / 16_384), key % 16_384, { value: null, styleId: st })
          continue
        }
        const row = Math.floor(key / 16_384), col = key - row * 16_384
        const data: CellData = { value: c.formula !== undefined ? null : c.value }
        if (c.formula !== undefined) data.formula = c.formula
        if (c.arrayRange) data.arrayRange = structuredClone(c.arrayRange)
        const st = style(c.styleId)
        if (st) data.styleId = st
        wb.setCell(id, row, col, data)
      }
      for (const [k, v] of s.rowHeights) wb.setRowHeight(id, k, v)
      for (const [k, v] of s.colWidths) wb.setColWidth(id, k, v)
      for (const k of s.hiddenRows) wb.setRowHidden(id, k, true)
      for (const k of s.hiddenCols) wb.setColHidden(id, k, true)
      for (const [k, v] of s.comments) wb.setComment(id, Math.floor(k / 16_384), k % 16_384, structuredClone(v))
      for (const [k, v] of s.hyperlinks) wb.setHyperlink(id, Math.floor(k / 16_384), k % 16_384, { ...v })
      const props = remapIds(structuredClone(s.props), ids)
      for (const [k, v] of Object.entries(props)) {
        if (k === 'name') continue
        wb.setSheetProp(id, k as keyof typeof props, v as never)
      }
    }
    if (src.names.length) wb.setNames(remapIds(structuredClone(src.names), ids))
    wb.setWorkbookProps(structuredClone(src.props))
  })
  impl.createEngine(wb)
  return wb
}
