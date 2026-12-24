/** The sheet while a tool of the gallery is chosen: the next drag (or, for freeforms, the next clicks) draws. */
import { useEffect, useRef, useState } from 'react'
import { route, type RouteEnd } from '@core/shapes/connect'
import { drawnBox, straightened } from '@core/shapes/edit'
import { freeform, outline, pathData } from '@core/shapes/geometry'
import { DEFAULT_SIZE, newFreeform, type NewShape } from '@core/shapes/make'
import { type Axes, type Place, type Placed } from '@core/shapes/place'
import type { Viewport } from '../grid/layout'
import { siteNear } from './drag'
import { controlShape, insertShape } from './insert'
import { editText } from './objectEdit'
import { snapped, toSheet } from './scene'
import { useObjects, type Tool } from './state'
import { useDoc } from '../state/doc'

type Pt = { x: number; y: number }
interface Keys { shiftKey: boolean; altKey: boolean; ctrlKey: boolean; metaKey: boolean }
interface Draft { shape: NewShape; place: Place }

export function DrawSurface({ tool, vp, axes, items, screen, onSites }: {
  tool: Tool; vp: () => Viewport | null; axes: () => Axes
  /** Objects at zoom 1. */
  items: () => Iterable<Placed>
  /** Where a point of the sheet (zoom 1) is in the grid's box. */
  screen: (p: Pt) => Pt
  onSites: (s: { id: string; hit?: number } | null) => void
}): React.JSX.Element {
  const root = useRef<HTMLDivElement>(null), [draft, setDraft] = useState<Draft | null>(null), [points, setPoints] = useState<Pt[]>([]), [hover, setHover] = useState<Pt | null>(null)
  const from = useRef<{ at: Pt; near: ReturnType<typeof siteNear> } | null>(null), draw = useRef<Pt[]>([])
  const stop = () => { onSites(null); useObjects.setState({ tool: null }) }
  const at = (e: { clientX: number; clientY: number }): Pt => { const r = root.current!.getBoundingClientRect(); return toSheet(vp()!, axes(), e.clientX - r.left, e.clientY - r.top) }
  const isLine = tool.kind === 'shape' && tool.shape.kind === 'line', zoom = vp()?.geom.zoom ?? 1
  const snap = (p: Pt, e: Keys): Pt => (e.altKey ? { x: snapped(axes().cols, p.x), y: snapped(axes().rows, p.y) } : p)

  const finishPath = (list: Pt[], closed: boolean, curve: boolean) => {
    if (list.length < 2) return stop()
    const x = Math.min(...list.map((p) => p.x)), y = Math.min(...list.map((p) => p.y)), w = Math.max(1, Math.max(...list.map((p) => p.x)) - x), h = Math.max(1, Math.max(...list.map((p) => p.y)) - y)
    insertShape(newFreeform(freeform(list.map((p) => [(p.x - x) / w, (p.y - y) / h] as const), closed, curve), closed), { x, y, w, h, rot: 0, flipH: false, flipV: false }, tool.label)
    stop()
  }
  useEffect(() => {
    const key = (e: KeyboardEvent) => {
      if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); stop() } else if (e.key === 'Enter' && tool.kind === 'freeform') { e.preventDefault(); e.stopPropagation(); finishPath(points, false, false) }
    }
    window.addEventListener('keydown', key, true)
    return () => window.removeEventListener('keydown', key, true)
  })

  const shapeOf = (): NewShape => {
    if (tool.kind === 'control') { const { w: _w, h: _h, ...s } = controlShape(tool.type); return s }
    return tool.kind === 'shape' ? tool.shape : newFreeform('', false)
  }
  const make = (now: Pt, e: Keys): Draft => {
    const start = from.current!, shape = shapeOf()
    if (isLine) {
      const near = e.altKey ? null : siteNear(items(), now.x, now.y, 12 / zoom), p = e.shiftKey ? straightened(start.at.x, start.at.y, now.x, now.y) : now
      const a: RouteEnd = start.near?.end ?? start.at, b: RouteEnd = near?.end ?? p, r = route(a, b, shape.geom)
      onSites(near ?? start.near)
      const ends = { ...(start.near?.end ? { start: { id: start.near.id, site: start.near.hit! } } : {}), ...(near?.end ? { end: { id: near.id, site: near.hit! } } : {}) }
      return { shape: { ...shape, geom: r.geom, ...(Object.keys(ends).length ? { ends } : {}) }, place: r.place }
    }
    const p = snap(now, e), s = snap(start.at, e)
    return { shape, place: { ...drawnBox(s.x, s.y, p.x, p.y, { square: e.shiftKey, center: e.ctrlKey || e.metaKey }), flipH: false, flipV: false } }
  }

  const onPointerDown = (e: React.PointerEvent) => {
    e.preventDefault(); e.stopPropagation()
    if (e.button !== 0) return stop()
    const p = at(e)
    if (tool.kind === 'freeform') {
      const first = points[0]
      if (points.length > 2 && Math.hypot(p.x - first.x, p.y - first.y) < 8 / zoom) finishPath(points, true, false)
      else setPoints([...points, p])
      return
    }
    e.currentTarget.setPointerCapture(e.pointerId)
    draw.current = [p]
    from.current = { at: p, near: isLine && !e.altKey ? siteNear(items(), p.x, p.y, 12 / zoom) : null }
  }
  const onPointerMove = (e: React.PointerEvent) => {
    const p = at(e)
    if (tool.kind === 'freeform') { if (points.length) setHover(p); return }
    if (!from.current) { if (isLine) onSites(siteNear(items(), p.x, p.y, 12 / zoom)); return }
    if (tool.kind === 'scribble') {
      const last = draw.current[draw.current.length - 1]
      if (Math.hypot(p.x - last.x, p.y - last.y) * zoom >= 3) { draw.current.push(p); setPoints([...draw.current]) }
      return
    }
    setDraft(make(p, e))
  }
  const onPointerUp = (e: React.PointerEvent) => {
    const start = from.current
    if (!start || tool.kind === 'freeform') return
    const p = at(e), tiny = Math.hypot(p.x - start.at.x, p.y - start.at.y) * zoom < 4
    if (tool.kind === 'scribble') { const l = draw.current, a = l[0], b = l[l.length - 1]; from.current = null; return finishPath(l, l.length > 8 && Math.hypot(a.x - b.x, a.y - b.y) * zoom < 10, true) }
    // A click puts one of the usual size there.
    let d = make(p, e)
    if (tiny) {
      const c = tool.kind === 'control' ? controlShape(tool.type) : null, w = c?.w ?? DEFAULT_SIZE, h = c?.h ?? DEFAULT_SIZE
      d = isLine ? { shape: tool.kind === 'shape' ? tool.shape : d.shape, place: { ...d.place, x: start.at.x, y: start.at.y, w, h, rot: 0, flipH: false, flipV: false } } : { shape: d.shape, place: { ...d.place, x: start.at.x, y: start.at.y, w, h } }
    }
    from.current = null
    // A scroll bar drawn wider than high lies flat.
    if (d.shape.control?.type === 'scrollBar' && d.place.w > d.place.h) d = { ...d, shape: { ...d.shape, control: { ...d.shape.control, horizontal: true } } }
    const id = insertShape(d.shape, d.place, tool.label)
    stop()
    if (d.shape.textBox) editText(useDoc.getState().activeSheetId, id)
  }

  const marks = [...points, ...(hover && tool.kind === 'freeform' ? [hover] : [])].map(screen)
  let shown: React.ReactNode = null
  if (draft) {
    const { place: p, shape } = draft, o = outline(shape.geom ?? { preset: 'rect' }, p.w, p.h)
    // The outline as it will be, point by point through the sheet's own scale.
    const c = screen({ x: p.x + p.w / 2, y: p.y + p.h / 2 })
    shown = <g transform={`translate(${c.x} ${c.y}) scale(${zoom}) rotate(${p.rot}) scale(${p.flipH ? -1 : 1} ${p.flipV ? -1 : 1}) translate(${-p.w / 2} ${-p.h / 2})`}>{o.paths.map((x, i) => <path key={i} d={pathData(x.segs)} fill={x.fill === 'none' || shape.kind === 'line' ? 'none' : 'color-mix(in srgb, var(--accent) 12%, transparent)'} stroke="var(--accent)" strokeWidth={1.25 / zoom} />)}</g>
  }
  return (
    <div ref={root} className="obj-draw" role="application" aria-label={`Drawing: ${tool.label}`} onPointerDown={onPointerDown} onPointerMove={onPointerMove} onPointerUp={onPointerUp} onPointerCancel={stop}
      onContextMenu={(e) => { e.preventDefault(); e.stopPropagation() }} onDoubleClick={() => { if (tool.kind === 'freeform') finishPath(points.slice(0, -1).length > 1 ? dropTwin(points) : points, false, false) }}>
      <svg width="100%" height="100%">
        {shown}
        {marks.length > 1 && <polyline points={marks.map((m) => `${m.x},${m.y}`).join(' ')} fill="none" stroke="var(--accent)" strokeWidth={1.5} />}
        {tool.kind === 'freeform' && marks[0] && <circle cx={marks[0].x} cy={marks[0].y} r={4} fill="none" stroke="var(--accent)" />}
      </svg>
    </div>
  )
}
/** A double click sets its point twice. */
const dropTwin = (l: Pt[]): Pt[] => { const a = l[l.length - 1], b = l[l.length - 2]; return b && Math.hypot(a.x - b.x, a.y - b.y) < 4 ? l.slice(0, -1) : l }
