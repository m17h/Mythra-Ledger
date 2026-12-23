/** The gradients Excel's Fill Effects dialog offers: a shading style with its variants, from two colours. */
import type { GradientFill } from '@core/model/types'

export type Shading = 'horizontal' | 'vertical' | 'diagonalUp' | 'diagonalDown' | 'corner' | 'center'
export const GRADIENT_SHADINGS: [Shading, string][] = [['horizontal', 'Horizontal'], ['vertical', 'Vertical'], ['diagonalUp', 'Diagonal up'], ['diagonalDown', 'Diagonal down'], ['corner', 'From corner'], ['center', 'From center']]

const DEGREE = { horizontal: 90, vertical: 0, diagonalUp: 45, diagonalDown: 135 }
const stops = (...colors: string[]) => colors.map((color, i) => ({ position: i / (colors.length - 1), color }))

export function gradientVariants(shading: Shading, from: string, to: string): GradientFill[] {
  if (shading === 'center') return [{ type: 'path', left: 0.5, right: 0.5, top: 0.5, bottom: 0.5, stops: stops(from, to) }]
  if (shading === 'corner') return [[0, 0], [1, 0], [0, 1], [1, 1]].map(([x, y]) => ({ type: 'path', left: x, right: x, top: y, bottom: y, stops: stops(from, to) }))
  return [stops(from, to), stops(to, from), stops(from, to, from)].map((s) => ({ type: 'linear', degree: DEGREE[shading], stops: s }))
}

/** The two colours and the shading style of a gradient; `known` is false when the dialog could not have made it. */
export function readGradient(g: GradientFill): { shading: Shading; from: string; to: string; known: boolean } {
  const first = g.stops[0]?.color ?? '#FFFFFF', second = g.stops[1]?.color ?? first
  const shading: Shading = g.type === 'path' ? (g.left === 0.5 ? 'center' : 'corner') : (Object.entries(DEGREE).find(([, d]) => d === (g.degree ?? 0))?.[0] as Shading | undefined) ?? 'horizontal'
  const sig = (x: GradientFill) => JSON.stringify([x.type, x.type === 'linear' ? x.degree ?? 0 : [x.left ?? 0, x.right ?? 0, x.top ?? 0, x.bottom ?? 0], x.stops.map((s) => [s.position, s.color])])
  const known = gradientVariants(shading, first, second).some((v) => sig(v) === sig(g))
  return { shading, from: first, to: second, known }
}
