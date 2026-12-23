/**
 * A chart on a sheet that can be worked in: pointing at a value shows it, a click in the selected
 * chart selects an element, titles, legend, labels and the plot area can be dragged, and a double
 * click opens the element's options (or types in a title). The chart as a whole is moved and sized
 * by objects/ObjectLayer.tsx.
 */
import { useCallback, useEffect, useLayoutEffect, useRef, useState } from 'react'
import type { ChartData } from '@core/charts/data'
import { axisTitleOf, canMove, canResize, elementName, moveLabel, parseElement, placeElement, setAxisTitle } from '@core/charts/edit'
import { hitMark } from '@core/charts/hit'
import { resizeRect, type HandleId } from '@core/charts/anchor'
import { chartTitle, type ChartScene } from '@core/charts/scene'
import type { ChartDef } from '@core/model/types'
import type { Workbook } from '@core/model/workbook'
import { focusGrid } from '../grid/controller'
import { ChartView } from '../objects/LazyChartView'
import { useObjects } from '../objects/state'
import { editChart, openFieldButton, openFormat } from './chartActions'
import { selectElement, setShownChart, shownChart, useCharts, type ShownChart } from './state'
import './charts.css'

interface Box { x: number; y: number; w: number; h: number }
interface Drag { el: string; handle: HandleId | 'move'; sx: number; sy: number; box: Box; now: Box; moved: boolean; id: number; target: Element }
export interface ChartObjectProps { wb: Workbook; sheetId: string; chart: ChartDef; pxWidth: number; pxHeight: number; zoom: number; version: number; selected: boolean }

const HANDLES: HandleId[] = ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w']
/** Most points of a series that get a mark when it is selected. */
const MANY = 60

/** The element at a place in the picture (window coordinates). */
function elementAt(root: Element, shown: ShownChart, x: number, y: number, clientX: number, clientY: number): string {
  const { scene } = shown, known = (id: string | null | undefined) => (id && id !== 'area' && id !== 'plot' && !id.startsWith('axis:series') ? id : null)
  // Lines are thin: look around the pointer as well.
  for (const [dx, dy] of [[0, 0], [0, -3], [0, 3], [-3, 0], [3, 0]]) {
    const node = document.elementFromPoint(clientX + dx, clientY + dy)?.closest('[data-el]')
    const id = node && root.contains(node) ? known(node.getAttribute('data-el')) : null
    if (id) return id
  }
  const near = hitMark(scene, x, y, 6)
  if (near && near.series >= 0) return `series:${near.series}`
  const boxes = scene.elements.filter((e) => e.id !== 'area' && x >= e.x && x <= e.x + e.w && y >= e.y && y <= e.y + e.h).sort((a, b) => a.w * a.h - b.w * b.h)
  return boxes[0]?.id ?? 'area'
}

export function ChartObject(p: ChartObjectProps): React.JSX.Element {
  const root = useRef<HTMLDivElement>(null)
  const [shown, setShown] = useState<ShownChart | null>(null)
  const element = useCharts((s) => (p.selected ? s.element : 'area')), typing = useCharts((s) => (p.selected ? s.typing : null))
  const [tip, setTip] = useState<{ x: number; y: number; text: string } | null>(null)
  const [drag, setDrag] = useState<Drag | null>(null)
  const dragRef = useRef<Drag | null>(null)
  const [marks, setMarks] = useState<{ boxes: Box[]; dots: [number, number][] }>({ boxes: [], dots: [] })
  const mine = useRef<ShownChart | null>(null)
  const { zoom, chart } = p, width = p.pxWidth / zoom, height = p.pxHeight / zoom

  const onScene = useCallback((scene: ChartScene, data: ChartData) => {
    const s = { scene, data, chart }
    mine.current = s
    setShown(s)
    setShownChart(chart.id, s)
  }, [chart])
  useEffect(() => () => { if (shownChart(chart.id) === mine.current) setShownChart(chart.id, null) }, [chart.id])

  // Where the selected element is drawn now.
  useLayoutEffect(() => {
    const svg = root.current?.querySelector('svg.chart-svg')
    if (!shown || !svg || element === 'area') { setMarks({ boxes: [], dots: [] }); return }
    const e = parseElement(element), at = svg.getBoundingClientRect(), dots: [number, number][] = []
    let boxes: Box[] = []
    if (e.kind === 'series' || e.kind === 'point') {
      for (const m of shown.scene.marks) if (m.series === e.series) {
        const step = e.kind === 'series' ? Math.max(1, Math.ceil(m.index.length / MANY)) : 1
        for (let j = 0; j < m.index.length; j += step) {
          if (e.kind === 'point' && m.index[j] !== e.index) continue
          if (m.w && m.h) for (const [fx, fy] of e.kind === 'point' ? [[0, 0], [1, 0], [0, 1], [1, 1]] : [[0.5, 0], [0.5, 1]]) dots.push([(m.x[j] + m.w[j] * fx) * zoom, (m.y[j] + m.h[j] * fy) * zoom])
          else if (m.arcs) { const a = m.arcs[j], c = (r: number, t: number): [number, number] => [(a.cx + r * Math.cos(t)) * zoom, (a.cy + r * Math.sin(t)) * zoom]; dots.push(c(a.r1, a.a0), c(a.r1, a.a1), ...(e.kind === 'point' ? [c(a.r0, a.a0)] : [])) } else dots.push([m.x[j] * zoom, m.y[j] * zoom])
        }
      }
    } else {
      const own = shown.scene.elements.find((x) => x.id === element)
      if (own) boxes = [{ x: own.x * zoom, y: own.y * zoom, w: own.w * zoom, h: own.h * zoom }]
      else {
        const kind = e.kind === 'upBars' || e.kind === 'downBars' ? 'updown' : element, many = e.kind === 'labels'
        const rects = [...svg.querySelectorAll(many ? `[data-el^="label:${e.series}:"]` : `[data-el="${kind}"]`)].slice(0, 200).map((n) => ({ el: n.getAttribute('data-el'), r: n.getBoundingClientRect() }))
        const by = new Map<string, Box>()
        for (const { el, r } of rects) {
          const b = { x: r.left - at.left, y: r.top - at.top, w: r.width, h: r.height }, was = by.get(el!)
          by.set(el!, was ? { x: Math.min(was.x, b.x), y: Math.min(was.y, b.y), w: Math.max(was.x + was.w, b.x + b.w) - Math.min(was.x, b.x), h: Math.max(was.y + was.h, b.y + b.h) - Math.min(was.y, b.y) } : b)
        }
        boxes = [...by.values()]
      }
    }
    setMarks({ boxes, dots })
  }, [shown, element, zoom, p.pxWidth, p.pxHeight])

  const local = (e: { clientX: number; clientY: number }): [number, number] => { const r = root.current!.getBoundingClientRect(); return [(e.clientX - r.left) / zoom, (e.clientY - r.top) / zoom] }

  const start = (e: React.PointerEvent, el: string, handle: HandleId | 'move', box: Box) => {
    e.stopPropagation()
    e.preventDefault()
    const d: Drag = { el, handle, sx: e.clientX, sy: e.clientY, box, now: box, moved: false, id: e.pointerId, target: e.currentTarget }
    e.currentTarget.setPointerCapture(e.pointerId)
    dragRef.current = d
    setDrag(d)
    setTip(null)
  }
  const cancel = () => {
    const d = dragRef.current
    if (!d) return
    dragRef.current = null
    setDrag(null)
    try { d.target.releasePointerCapture(d.id) } catch { /* already released */ }
  }
  useEffect(() => {
    if (!drag) return
    const key = (e: KeyboardEvent) => { if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); cancel() } }
    window.addEventListener('keydown', key, true)
    return () => window.removeEventListener('keydown', key, true)
  }, [!!drag]) // eslint-disable-line react-hooks/exhaustive-deps

  /** Drawn box of an element in scene pixels. */
  const boxOf = (el: string): Box | null => {
    const own = shown?.scene.elements.find((x) => x.id === el)
    if (own) return { x: own.x, y: own.y, w: own.w, h: own.h }
    const n = [...(root.current?.querySelectorAll(`[data-el="${el}"]`) ?? [])].map((x) => x.getBoundingClientRect())
    if (!n.length) return null
    const [x0, y0] = local({ clientX: Math.min(...n.map((r) => r.left)), clientY: Math.min(...n.map((r) => r.top)) }), [x1, y1] = local({ clientX: Math.max(...n.map((r) => r.right)), clientY: Math.max(...n.map((r) => r.bottom)) })
    return { x: x0, y: y0, w: x1 - x0, h: y1 - y0 }
  }

  const onPointerDown = (e: React.PointerEvent) => {
    if (!shown || (e.button !== 0 && e.button !== 2)) return
    const [x, y] = local(e), hit = elementAt(root.current!, shown, x, y, e.clientX, e.clientY)
    if (hit.startsWith('button:')) {
      // Not a drag: with the pointer captured, the click would not reach the button.
      e.stopPropagation()
      e.preventDefault()
      useObjects.getState().select({ sheetId: p.sheetId, id: chart.id, kind: 'chart' })
      return
    }
    // The first click selects the chart (ObjectLayer).
    if (!p.selected) return
    const h = parseElement(hit), cur = parseElement(element)
    let next = hit
    if (h.kind === 'series') {
      const m = hitMark(shown.scene, x, y, 10)
      // A second click on a series takes the point under the pointer.
      if ((cur.kind === 'series' || cur.kind === 'point') && cur.series === h.series && m && m.series === h.series && !(e.button === 2 && cur.kind === 'series')) next = `point:${m.series}:${m.index}`
    } else if (h.kind === 'label') next = (cur.kind === 'labels' || cur.kind === 'label') && cur.series === h.series ? hit : `labels:${h.series}`
    else if (h.kind === 'legendEntry') next = element === 'legend' || cur.kind === 'legendEntry' ? hit : 'legend'
    else if (h.kind === 'updown') next = 'upBars'
    if (typing) finishTyping(true)
    selectElement(next)
    if (e.button === 2) return
    const by = h.kind === 'legendEntry' ? 'legend' : next
    const box = canMove(chart, by) && (by !== 'plot' || element === 'plot') ? boxOf(by) : null
    if (box) start(e, by, 'move', box)
  }
  const onPointerMove = (e: React.PointerEvent) => {
    const d = dragRef.current
    if (d) {
      const dx = (e.clientX - d.sx) / zoom, dy = (e.clientY - d.sy) / zoom
      if (!d.moved && Math.hypot(dx, dy) * zoom < 3) return
      const b = d.handle === 'move' ? { ...d.box, x: Math.max(0, Math.min(width - d.box.w, d.box.x + dx)), y: Math.max(0, Math.min(height - d.box.h, d.box.y + dy)) } : resizeRect(d.box, d.handle, dx, dy, false, 20)
      const next = { ...d, now: b, moved: true }
      dragRef.current = next
      setDrag(next)
      return
    }
    if (!shown || e.buttons) { if (tip) setTip(null); return }
    const [x, y] = local(e), m = hitMark(shown.scene, x, y)
    const same = !!m && !!tip && tip.text === m.tip && tip.x === m.x && tip.y === m.y
    if (m ? !same : tip) setTip(m ? { x: m.x, y: m.y, text: m.tip } : null)
  }
  const onPointerUp = () => {
    const d = dragRef.current
    cancel()
    if (!d?.moved || !shown) return
    const e = parseElement(d.el)
    if (e.kind === 'label') editChart('Move label', (def) => moveLabel(def, shown.scene, e.series!, e.index!, d.now.x - d.box.x, d.now.y - d.box.y))
    else editChart(d.handle === 'move' ? `Move ${elementName(chart, d.el).toLowerCase()}` : `Resize ${elementName(chart, d.el).toLowerCase()}`, (def) => placeElement(def, shown.scene, d.el, d.now))
  }

  const finishTyping = (keep: boolean) => {
    const field = root.current?.querySelector<HTMLTextAreaElement>('.chart-typing'), el = useCharts.getState().typing
    if (!el) return
    useCharts.setState({ typing: null })
    if (keep && field) {
      const text = field.value.trim()
      if (el === 'title') editChart('Chart title', { title: text, titleRef: undefined })
      else editChart('Axis title', (d) => setAxisTitle(d, parseElement(el).axis!, text))
    }
    focusGrid()
  }

  const onDoubleClick = (e: React.MouseEvent) => {
    e.stopPropagation()
    if (!shown || (e.target as Element).closest('.chart-typing')) return
    const [x, y] = local(e), hit = elementAt(root.current!, shown, x, y, e.clientX, e.clientY), k = parseElement(hit).kind
    if (hit.startsWith('button:')) return
    if (k === 'title' || k === 'axisTitle') { selectElement(hit); useCharts.setState({ typing: hit }) } else openFormat()
  }
  const typed = typing === 'title' && shown ? chartTitle(chart, shown.data) : typing ? axisTitleOf(chart, parseElement(typing).axis!) ?? '' : ''
  const typingBox = typing ? boxOf(typing) : null
  const outline = drag?.moved ? [{ x: drag.now.x * zoom, y: drag.now.y * zoom, w: drag.now.w * zoom, h: drag.now.h * zoom }] : marks.boxes

  return (
    <div ref={root} className="chart-object" onPointerDown={onPointerDown} onPointerMove={onPointerMove} onPointerUp={onPointerUp} onPointerCancel={cancel} onLostPointerCapture={() => dragRef.current && cancel()}
      onPointerLeave={() => setTip(null)} onDoubleClick={onDoubleClick}
      onClick={(e) => {
        // Field buttons work at the first click.
        const b = (e.target as Element).closest('[data-el^="button:"]')
        if (b) { const r = b.getBoundingClientRect(); openFieldButton(chart.id, b.getAttribute('data-el')!.slice(7), r.left, r.bottom + 2) }
      }}>
      <ChartView wb={p.wb} sheetId={p.sheetId} chart={chart} width={width} height={height} pxWidth={p.pxWidth} pxHeight={p.pxHeight} version={p.version} onScene={onScene} />
      {p.selected && element !== 'area' && (
        <div className="chart-marks" aria-hidden="true">
          {outline.map((b, i) => (
            <div key={i} className={`chart-mark ${drag?.moved ? 'dragging' : ''}`} style={{ left: b.x - 2, top: b.y - 2, width: b.w + 4, height: b.h + 4 }}>
              {!drag && canResize(chart, element) && HANDLES.map((h) => <span key={h} className={`obj-handle h-${h}`} onPointerDown={(e) => { const box = boxOf(element); if (box && e.button === 0) start(e, element, h, box) }} />)}
            </div>
          ))}
          {!drag && marks.dots.map(([x, y], i) => <span key={i} className="chart-dot" style={{ left: x, top: y }} />)}
        </div>
      )}
      {typing && typingBox && (
        <textarea className="chart-typing" aria-label={elementName(chart, typing)} autoFocus rows={1} defaultValue={typed} onFocus={(e) => e.currentTarget.select()}
          style={{ left: Math.max(0, Math.min(p.pxWidth - 160, (typingBox.x + typingBox.w / 2) * zoom - 80)), top: Math.max(0, Math.min(p.pxHeight - 30, (typingBox.y + typingBox.h / 2) * zoom - 14)) }}
          onPointerDown={(e) => e.stopPropagation()} onBlur={() => finishTyping(true)}
          onKeyDown={(e) => {
            e.stopPropagation()
            if (e.key === 'Escape') { e.preventDefault(); finishTyping(false) } else if (e.key === 'Enter' && !e.shiftKey) { e.preventDefault(); finishTyping(true) }
          }} />
      )}
      {tip && !drag && <Tip {...tip} zoom={zoom} w={p.pxWidth} h={p.pxHeight} />}
    </div>
  )
}

function Tip({ x, y, text, zoom, w, h }: { x: number; y: number; text: string; zoom: number; w: number; h: number }): React.JSX.Element {
  const ref = useRef<HTMLDivElement>(null)
  const [size, setSize] = useState<[number, number]>([0, 0])
  useLayoutEffect(() => { const el = ref.current!; setSize([el.offsetWidth, el.offsetHeight]) }, [text])
  const top = y * zoom - size[1] - 10
  return <div ref={ref} className="chart-tip" role="tooltip" style={{ left: Math.max(2, Math.min(w - size[0] - 2, x * zoom - size[0] / 2)), top: top < 2 ? Math.min(h - size[1] - 2, y * zoom + 14) : top }}>{text}</div>
}
