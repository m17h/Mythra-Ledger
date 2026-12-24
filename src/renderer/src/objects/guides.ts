/**
 * Smart guides: while an object is moved or sized, its edges and centre go to those of the objects
 * around it, and to the places where the gaps between neighbours are equal. Pure TS; px of the sheet at zoom 1.
 */
import type { Box } from '@core/shapes/types'

/** A line to show. `gap`: the distance between two neighbours, drawn with ends. */
export interface Guide { x1: number; y1: number; x2: number; y2: number; gap?: boolean }
/** What of a box moves along an axis: all of it, or one side. */
export type Pull = 'all' | 'lo' | 'hi' | null
interface Span { lo: number; hi: number; /** The same across. */ from: number; to: number }

const across = (b: Box): Span => ({ lo: b.x, hi: b.x + b.w, from: b.y, to: b.y + b.h })
const down = (b: Box): Span => ({ lo: b.y, hi: b.y + b.h, from: b.x, to: b.x + b.w })
const NEAR = 0.05
const same = (a: number, b: number) => Math.abs(a - b) < NEAR

/** Objects beside each other with `m`, in order, and the gaps between those that follow each other. */
function rowOf(m: Span, others: readonly Span[]): { row: Span[]; gaps: { a: Span; b: Span; size: number }[]; before?: Span; after?: Span } {
  const row = others.filter((o) => o.from < m.to && o.to > m.from).sort((a, b) => a.lo - b.lo), gaps: { a: Span; b: Span; size: number }[] = []
  for (let i = 1; i < row.length; i++) if (row[i].lo - row[i - 1].hi > 1) gaps.push({ a: row[i - 1], b: row[i], size: row[i].lo - row[i - 1].hi })
  const mid = (m.lo + m.hi) / 2, side = (o: Span) => (o.lo + o.hi) / 2 < mid
  return { row, gaps, before: row.filter(side).sort((a, b) => b.hi - a.hi)[0], after: row.filter((o) => !side(o)).sort((a, b) => a.lo - b.lo)[0] }
}

/** How far to go along one axis to the nearest line or equal gap within `reach`. */
function pullOf(m: Span, others: readonly Span[], pull: Pull, reach: number): number {
  let best = 0, least = reach
  const take = (by: number) => { if (Math.abs(by) < least) { least = Math.abs(by); best = by } }
  if (!pull) return 0
  const lo = pull !== 'hi', hi = pull !== 'lo'
  for (const o of others) for (const at of [o.lo, o.hi]) { if (lo) take(at - m.lo); if (hi) take(at - m.hi) }
  if (pull === 'all') for (const o of others) take((o.lo + o.hi - m.lo - m.hi) / 2)
  const { gaps, before, after } = rowOf(m, others)
  if (pull === 'all' && before && after && after.lo - before.hi > m.hi - m.lo) take((before.hi + after.lo - m.lo - m.hi) / 2)
  const sizes = gaps.map((g) => g.size)
  if (pull === 'lo' && after && after.lo > m.hi) sizes.push(after.lo - m.hi)
  if (pull === 'hi' && before && before.hi < m.lo) sizes.push(m.lo - before.hi)
  for (const s of sizes) { if (lo && before) take(before.hi + s - m.lo); if (hi && after) take(after.lo - s - m.hi) }
  return best
}

/** Lines and gaps that `m` meets along one axis. `x`: the axis runs across. */
function met(m: Span, others: readonly Span[], pull: Pull, x: boolean): Guide[] {
  if (!pull) return []
  const out: Guide[] = [], add = (at: number, from: number, to: number) => out.push(x ? { x1: at, x2: at, y1: from, y2: to } : { y1: at, y2: at, x1: from, x2: to })
  const line = (at: number, hits: (o: Span) => boolean) => { const on = others.filter(hits); if (on.length) add(at, Math.min(m.from, ...on.map((o) => o.from)), Math.max(m.to, ...on.map((o) => o.to))) }
  if (pull !== 'hi') line(m.lo, (o) => same(o.lo, m.lo) || same(o.hi, m.lo))
  if (pull !== 'lo') line(m.hi, (o) => same(o.lo, m.hi) || same(o.hi, m.hi))
  if (pull === 'all') line((m.lo + m.hi) / 2, (o) => same((o.lo + o.hi) / 2, (m.lo + m.hi) / 2))
  const { gaps, before, after } = rowOf(m, others), own = [...(before && m.lo - before.hi > 1 ? [{ a: before, b: m, size: m.lo - before.hi }] : []), ...(after && after.lo - m.hi > 1 ? [{ a: m, b: after, size: after.lo - m.hi }] : [])]
  // The gap m stands in is none any more.
  const rest = gaps.filter((g) => g.b.lo <= m.lo + NEAR || g.a.hi >= m.hi - NEAR)
  const equal = own.flatMap((g) => { const like = [...own, ...rest].filter((o) => o !== g && same(o.size, g.size)); return like.length ? [g, ...like] : [] })
  for (const g of new Set(equal)) {
    const c = (Math.max(g.a.from, g.b.from) + Math.min(g.a.to, g.b.to)) / 2
    out.push(x ? { x1: g.a.hi, x2: g.b.lo, y1: c, y2: c, gap: true } : { y1: g.a.hi, y2: g.b.lo, x1: c, x2: c, gap: true })
  }
  return out
}

export function snapTo(m: Box, others: readonly Box[], pull: { x: Pull; y: Pull }, reach: number): { dx: number; dy: number } {
  return { dx: pullOf(across(m), others.map(across), pull.x, reach), dy: pullOf(down(m), others.map(down), pull.y, reach) }
}
export function guidesAt(m: Box, others: readonly Box[], pull: { x: Pull; y: Pull }): Guide[] {
  return [...met(across(m), others.map(across), pull.x, true), ...met(down(m), others.map(down), pull.y, false)]
}
