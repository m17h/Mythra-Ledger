/**
 * Geometry of the outline gutters (brackets, + / - buttons, level buttons) beside the row and column
 * headers. Pure TS (no DOM), unit tested. Positions run along the axis (y for rows, x for columns).
 */
import type { RowColGroup } from '@core/model/types'
import { isCollapsed, maxOutlineLevel, normalizeGroups, summaryLine } from '@core/model/outline'
import { pageParts, type Viewport } from './layout'

export interface OutlineBar {
  group: RowColGroup
  /** Along the axis, relative to the pane. */
  from: number
  to: number
  /** Draw the tick that closes the bracket at its far end. */
  tick: 'from' | 'to' | null
}
export interface OutlineButton {
  group: RowColGroup
  collapsed: boolean
  /** Centre along the axis, relative to the pane. */
  at: number
  size: number
}
/** One detail line inside a group: a dot in the slot after its level. */
export interface OutlineDot {
  at: number
  level: number
}
/** Frozen lines and scrolling lines are clipped separately, like the grid's panes. */
export interface OutlinePane {
  pos: number
  size: number
  bars: OutlineBar[]
  buttons: OutlineButton[]
  dots: OutlineDot[]
}
export interface OutlineLayout {
  /** Width of one level's slot, and of the whole gutter, in px. */
  slot: number
  thickness: number
  /** Level buttons 1..levels. */
  levels: number
  panes: OutlinePane[]
}

export const outlineSlot = (zoom: number) => Math.max(12, Math.min(24, Math.round(16 * zoom)))

/** Null when the axis has no groups. */
export function outlineLayout(vp: Viewport, axis: 'row' | 'col', groups: readonly RowColGroup[], hidden: ReadonlySet<number>, before: boolean): OutlineLayout | null {
  if (!groups.length) return null
  const list = normalizeGroups(groups)
  const g = vp.geom
  const lines = axis === 'row' ? g.rows : g.cols
  const frozen = axis === 'row' ? g.frozenRows : g.frozenCols
  const header = axis === 'row' ? g.headerH : g.headerW
  const total = axis === 'row' ? vp.height : vp.width
  const scroll = axis === 'row' ? vp.scrollY : vp.scrollX
  const frozenPx = lines.offset(frozen)
  const slot = outlineSlot(g.zoom)
  const levels = maxOutlineLevel(list) + 1

  const pane = (pos: number, size: number, lo: number, hi: number, base: number): OutlinePane => {
    const out: OutlinePane = { pos, size, bars: [], buttons: [], dots: [] }
    const seen = lines.range(base, base + size)
    const first = Math.max(lo, seen.first)
    const last = Math.min(hi, seen.last)
    const y = (line: number) => lines.offset(line) - base
    const depth = new Map<number, number>()
    const taken = new Set<string>()
    for (const group of list) {
      if (group.end + 1 < first || group.start - 1 > last) continue
      const collapsed = isCollapsed(group, hidden)
      let line = summaryLine(group, before)
      // A group starting at the very first line has no line above it: its button goes below.
      const above = before && line >= 0
      if (line < 0) line = group.end + 1
      const shown = lines.size(line) > 0
      const mid = y(line) + lines.size(line) / 2
      if (shown && line >= lo && line <= hi && line >= first && line <= last) {
        out.buttons.push({ group, collapsed, at: mid, size: Math.min(slot - 3, Math.max(8, lines.size(line) - 2)) })
        taken.add(`${group.level}:${line}`)
      }
      if (collapsed) continue
      const a = y(Math.max(lo, group.start))
      const b = y(Math.min(hi, group.end) + 1)
      const start = Math.max(first, group.start)
      const end = Math.min(last, group.end)
      for (let i = start; i <= end; i++) if ((depth.get(i) ?? 0) < group.level) depth.set(i, group.level)
      if (b <= a) continue
      const from = shown && above ? Math.min(a, mid) : a
      const to = shown && !above ? Math.max(b, mid) : b
      if (to < 0 || from > size) continue
      const open = above ? group.end <= hi : group.start >= lo
      out.bars.push({ group, from, to, tick: open ? (above ? 'to' : 'from') : null })
    }
    for (const [line, level] of depth) {
      if (lines.size(line) > 0 && !taken.has(`${level + 1}:${line}`)) out.dots.push({ at: y(line) + lines.size(line) / 2, level })
    }
    return out
  }

  const panes: OutlinePane[] = []
  const room = Math.max(0, total - header)
  // On pages: a strip beside each, as the row headings stand.
  if (g.pages) {
    const parts = pageParts(vp)
    for (const { body: b } of axis === 'row' ? parts.rows : parts.cols) if (b) panes.push(pane(b.at, b.size, b.first, b.last, b.scroll + b.at - header))
    return { slot, thickness: levels * slot + 4, levels, panes }
  }
  if (frozen > 0 && frozenPx > 0) panes.push(pane(header, Math.min(frozenPx, room), 0, frozen - 1, 0))
  if (room > frozenPx) panes.push(pane(header + frozenPx, room - frozenPx, frozen, Number.MAX_SAFE_INTEGER, frozenPx + scroll))
  return { slot, thickness: levels * slot + 4, levels, panes }
}
