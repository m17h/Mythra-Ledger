/** Outline and handles of the selected objects. */
import type { HandleId } from '@core/charts/anchor'
import { outline } from '@core/shapes/geometry'
import { siteAt, sitesOf } from '@core/shapes/connect'
import type { Placed } from '@core/shapes/place'
import type { ShapeDef } from '@core/shapes/types'
import type { Guide } from './guides'
import { canTurn } from './objectEdit'

const HANDLES: [HandleId, number, number][] = [['nw', 0, 0], ['n', 0.5, 0], ['ne', 1, 0], ['e', 1, 0.5], ['se', 1, 1], ['s', 0.5, 1], ['sw', 0, 1], ['w', 0, 0.5]]
const CURSOR = ['ns-resize', 'nesw-resize', 'ew-resize', 'nwse-resize'], ANGLE: Record<HandleId, number> = { n: 0, ne: 45, e: 90, se: 135, s: 180, sw: 225, w: 270, nw: 315 }
/** Below this size only the corners have handles. */
const SMALL = 28

export function Frame({ item, ox, oy, zoom, quiet, children }: { item: Placed; ox: number; oy: number; zoom: number; /** Only the outline. */ quiet?: boolean; children?: React.ReactNode }): React.JSX.Element {
  const { ref, place: p } = item, o = ref.obj, s = ref.kind === 'shape' ? ref.obj : null, line = s?.kind === 'line'
  const at = (x: number, y: number) => ({ left: `${x * 100}%`, top: `${y * 100}%` })
  const grip = (g: string, style: React.CSSProperties, label: string, cls = '') => <span key={g} className={`obj-handle ${cls}`} data-grip={g} data-for={o.id} style={style} title={label || undefined} />
  let handles: React.ReactNode = null
  if (!quiet) {
    const geom = s && s.kind === 'shape' || line ? (s as ShapeDef).geom : undefined, adjust = geom ? outline(geom, p.w / zoom, p.h / zoom).handles : []
    handles = <>
      {line
        ? [grip('start', at(p.flipH ? 1 : 0, p.flipV ? 1 : 0), '', 'h-end'), grip('end', at(p.flipH ? 0 : 1, p.flipV ? 0 : 1), '', 'h-end')]
        : HANDLES.filter(([, x, y]) => (x !== 0.5 || p.w > SMALL) && (y !== 0.5 || p.h > SMALL)).map(([h, x, y]) => grip(h, { ...at(x, y), cursor: CURSOR[Math.round((ANGLE[h] + p.rot) / 45) % 4] }, ''))}
      {!line && canTurn(ref) && grip('turn', { left: '50%', top: -22 }, 'Rotate', 'h-turn')}
      {adjust.map((a) => grip(`adjust:${a.index}`, { left: (p.flipH ? p.w / zoom - a.x : a.x) * zoom, top: (p.flipV ? p.h / zoom - a.y : a.y) * zoom }, 'Change the form', 'h-adjust'))}
    </>
  }
  return (
    <div className={`obj-frame${quiet ? ' quiet' : ''}${line ? ' line' : ''}`} style={{ left: p.x - ox, top: p.y - oy, width: p.w, height: p.h, transform: p.rot ? `rotate(${p.rot}deg)` : undefined }}>
      {handles}
      {children}
    </div>
  )
}

/** What a dragged object lines up with, and equal gaps. */
export function Guides({ guides, at, ox, oy }: { guides: readonly Guide[]; at: (x: number, y: number) => { x: number; y: number }; ox: number; oy: number }): React.JSX.Element {
  return <>{guides.map((g, i) => { const a = at(g.x1, g.y1), b = at(g.x2, g.y2), tall = g.x1 === g.x2; return <span key={i} className={`obj-guide ${tall ? 'tall' : 'wide'}${g.gap ? ' gap' : ''}`} style={{ left: a.x - ox, top: a.y - oy, ...(tall ? { height: b.y - a.y } : { width: b.x - a.x }) }} /> })}</>
}

/** Connection sites of a shape while a connector is drawn or dragged. */
export function Sites({ item, ox, oy, zoom, hit }: { item: Placed; ox: number; oy: number; zoom: number; hit?: number }): React.JSX.Element {
  const p = item.place, n = sitesOf(item.ref.obj, p.w / zoom, p.h / zoom).length, one = { ...p, x: p.x / zoom, y: p.y / zoom, w: p.w / zoom, h: p.h / zoom }
  return <>{Array.from({ length: n }, (_, i) => { const s = siteAt(item.ref.obj, one, i)!; return <span key={i} className={`obj-site${i === hit ? ' hit' : ''}`} style={{ left: s.x * zoom - ox, top: s.y * zoom - oy }} /> })}</>
}
