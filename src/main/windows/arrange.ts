/** Where windows go: Arrange All and View Side by Side. The first one is the window in use. */
import type { Arrangement } from '../../shared/views'

export interface Place { x: number; y: number; width: number; height: number }

/** `length` in `n` parts without a gap: rounding must not leave a line of the desktop between them. */
const cut = (from: number, length: number, n: number, i: number): [number, number] => { const a = Math.round((length * i) / n), b = Math.round((length * (i + 1)) / n); return [from + a, b - a] }

export function arrange(how: Arrangement, n: number, area: Place): Place[] {
  if (n < 1) return []
  if (how === 'cascade') {
    const step = 28, turns = Math.min(n - 1, 8), width = area.width - step * turns, height = area.height - step * turns
    // The window in use is the last one, on top of the others.
    return Array.from({ length: n }, (_, i) => { const k = (n - 1 - i) % (turns + 1); return { x: area.x + step * k, y: area.y + step * k, width, height } })
  }
  const cols = how === 'horizontal' ? 1 : how === 'vertical' ? n : Math.ceil(Math.sqrt(n)), out: Place[] = []
  for (let c = 0; c < cols; c++) {
    // The last columns take what does not divide evenly.
    const rows = Math.floor(n / cols) + (c >= cols - (n % cols) ? 1 : 0), [x, width] = cut(area.x, area.width, cols, c)
    for (let r = 0; r < rows; r++) { const [y, height] = cut(area.y, area.height, rows, r); out.push({ x, y, width, height }) }
  }
  return out
}
