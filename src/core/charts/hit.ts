/** Which point of a chart is under the pointer. */
import type { ChartScene, SceneMarks } from './scene'

export interface MarkHit { series: number; index: number; tip: string; x: number; y: number }

/** The point at (x, y); points without a shape of their own are found within `reach` pixels. */
export function hitMark(scene: ChartScene, x: number, y: number, reach = 14): MarkHit | null {
  const give = (m: SceneMarks, k: number, px = m.x[k], py = m.y[k]): MarkHit => ({ series: m.series, index: m.index[k], tip: m.tip(k), x: px, y: py })
  let best: MarkHit | null = null, close = reach * reach
  // What was drawn last lies on top.
  for (let j = scene.marks.length - 1; j >= 0; j--) {
    const m = scene.marks[j]
    if (m.arcs) {
      for (let k = 0; k < m.arcs.length; k++) {
        const a = m.arcs[k], dx = x - a.cx, dy = y - a.cy, d = Math.hypot(dx, dy)
        if (d < a.r0 || d > a.r1) continue
        const turn = (((Math.atan2(dy, dx) - a.a0) % (Math.PI * 2)) + Math.PI * 2) % (Math.PI * 2)
        if (turn <= a.a1 - a.a0) return best ?? give(m, k)
      }
    } else if (m.w && m.h) {
      for (let k = m.x.length - 1; k >= 0; k--) {
        // Thin and flat bars are given a little room.
        const px = Math.max(0, (3 - m.w[k]) / 2), py = Math.max(0, (3 - m.h[k]) / 2)
        if (x >= m.x[k] - px && x <= m.x[k] + m.w[k] + px && y >= m.y[k] - py && y <= m.y[k] + m.h[k] + py) return best ?? give(m, k, m.x[k] + m.w[k] / 2, m.y[k])
      }
    } else {
      for (let k = 0; k < m.x.length; k++) {
        const dx = m.x[k] - x, dy = m.y[k] - y, d = dx * dx + dy * dy
        if (m.r ? d <= m.r[k] * m.r[k] : d < close) { close = m.r ? 0 : d; best = give(m, k) }
      }
    }
  }
  return best
}
