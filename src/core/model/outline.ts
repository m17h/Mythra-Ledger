/**
 * Outline (grouped rows / columns), pure helpers. `SheetProps.rowGroups` / `colGroups` hold nested
 * groups: for every level L, one group per unbroken run of lines at level L or deeper. That is what
 * Excel shows (one bracket each) and what `normalizeGroups` always returns; older documents may hold a
 * flat list with one entry per run of equal level.
 */
import type { RowColGroup, SheetProps } from './types'

/** Seven group levels make Excel's eight outline levels. */
export const MAX_OUTLINE_LEVEL = 7

type Groups = readonly RowColGroup[]

/** Outline level per line (lines without an entry are at level 0). */
export function outlineLevels(groups: Groups): Map<number, number> {
  const out = new Map<number, number>()
  for (const g of groups) for (let i = g.start; i <= g.end; i++) if ((out.get(i) ?? 0) < g.level) out.set(i, Math.min(MAX_OUTLINE_LEVEL, g.level))
  return out
}

/** The nested groups for given line levels; `collapsed` decides per group. */
export function groupsFromLevels(levels: ReadonlyMap<number, number>, collapsed: (start: number, end: number, level: number) => boolean = () => false): RowColGroup[] {
  const lines = [...levels].filter(([, l]) => l > 0).sort((a, b) => a[0] - b[0])
  const out: RowColGroup[] = []
  let max = 0
  for (const [, l] of lines) if (l > max) max = l
  for (let level = 1; level <= max; level++) {
    let start = -1
    let end = -2
    const close = () => {
      if (start < 0) return
      const g: RowColGroup = { start, end, level }
      if (collapsed(start, end, level)) g.collapsed = true
      out.push(g)
    }
    for (const [i, l] of lines) {
      if (l < level) continue
      if (i !== end + 1) {
        close()
        start = i
      }
      end = i
    }
    close()
  }
  return out
}

const known = new WeakMap<Groups, RowColGroup[]>()

/** Nested groups for any stored list (cached per list). Collapsed groups stay collapsed. */
export function normalizeGroups(groups: Groups): RowColGroup[] {
  let out = known.get(groups)
  if (out) return out
  const closed = groups.filter((g) => g.collapsed)
  out = groupsFromLevels(outlineLevels(groups), (start, end, level) => closed.some((g) => g.level === level && g.start <= start && g.end >= end) ||
    // a run made of several stored pieces is collapsed when all of them are
    (closed.length > 0 && covers(closed.filter((g) => g.level === level), start, end)))
  known.set(groups, out)
  return out
}

function covers(list: RowColGroup[], start: number, end: number): boolean {
  let at = start
  for (const g of [...list].sort((a, b) => a.start - b.start)) {
    if (g.start > at) return false
    if (g.end >= at) at = g.end + 1
    if (at > end) return true
  }
  return false
}

export const maxOutlineLevel = (groups: Groups) => groups.reduce((m, g) => Math.max(m, g.level), 0)

/** Test for lines inside a collapsed group. */
export function collapsedLines(groups: Groups): (line: number) => boolean {
  const closed = groups.filter((g) => g.collapsed)
  return (line) => closed.some((g) => line >= g.start && line <= g.end)
}

export const summaryBefore = (props: Pick<SheetProps, 'summaryAbove' | 'summaryLeft'>, axis: 'row' | 'col') => !!(axis === 'row' ? props.summaryAbove : props.summaryLeft)

/** The line holding a group's summary (and its + / - button); -1 when it would be before the first line. */
export const summaryLine = (g: Pick<RowColGroup, 'start' | 'end'>, before: boolean) => (before ? g.start - 1 : g.end + 1)

/** A collapsed group whose lines were unhidden by hand shows as open. */
export const isCollapsed = (g: RowColGroup, hidden: ReadonlySet<number>) => !!g.collapsed && hidden.has(g.start)

/**
 * Collapsed state from a file: Excel marks the SUMMARY line `collapsed`; the group is collapsed when its
 * lines are hidden too.
 */
export function groupsFromFile(levels: ReadonlyMap<number, number>, marked: ReadonlySet<number>, hidden: ReadonlySet<number>, before: boolean): RowColGroup[] {
  const allHidden = (a: number, b: number) => {
    for (let i = a; i <= b; i++) if (!hidden.has(i)) return false
    return true
  }
  return groupsFromLevels(levels, (start, end) => marked.has(summaryLine({ start, end }, before)) && allHidden(start, end))
}

/** What files store: the level of every line and the lines carrying the `collapsed` mark. */
export function groupsToFile(groups: Groups, before: boolean, hidden: ReadonlySet<number>): { levels: Map<number, number>; marked: Set<number>; max: number } {
  const list = normalizeGroups(groups)
  const marked = new Set<number>()
  for (const g of list) if (isCollapsed(g, hidden)) {
    const s = summaryLine(g, before)
    if (s >= 0) marked.add(s)
  }
  return { levels: outlineLevels(list), marked, max: maxOutlineLevel(list) }
}
