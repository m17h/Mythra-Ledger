/**
 * Floating drawing objects (charts, pictures) over the grid canvas.
 *
 * Objects live in sheet coordinates (anchored to cells). Each grid pane (frozen corner, frozen
 * rows, frozen columns, scrolling area) gets a clipped container with that pane's scroll
 * transform, so objects scroll, zoom and split across frozen panes exactly like cells do.
 * Selection frame + resize handles are drawn on a separate unclipped layer.
 */
import { useCallback, useEffect, useRef, useState, useSyncExternalStore } from 'react'
import type { ChartDef, ImageDef } from '@core/model/types'
import { anchorRect, rectToAnchor, resizeRect, type HandleId, type PxRect } from '@core/charts/anchor'
import { objectsCmd } from '../host/cmd'
const { sheetObjects, setObjectAnchors } = objectsCmd
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { refusal } from '../protection/guard'
import { gridCtl, subscribeViewport, viewportTick, focusGrid } from '../grid/controller'
import { panes, type Pane, type Viewport } from '../grid/layout'
import { placeInPanes } from './placement'
import { ChartObject } from '../charts/ChartObject'
import { ChartButtons } from '../charts/ChartButtons'
import { useObjects } from './state'
import { objectKeyDown, objectMenu } from './objectActions'
import { openMenu } from '../menus/menus'
import { run } from '../commands/registry'
import { modKey } from '../state/ui'
import './objects.css'

const HANDLES: HandleId[] = ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w']

interface DragState {
  id: string
  mode: 'move' | HandleId
  startX: number
  startY: number
  orig: PxRect
  rect: PxRect
  moved: boolean
  keepAspect: boolean
  /** Captured pointer (released when the drag is cancelled). */
  target: HTMLElement
  pointerId: number
}

/** Screen offset of sheet coordinates inside a pane. */

function snapToCells(vp: Viewport, r: PxRect, moving: boolean): PxRect {
  const g = vp.geom
  const sx = (x: number) => g.cols.offset(g.cols.indexAt(x + g.cols.size(g.cols.indexAt(x)) / 2))
  const sy = (y: number) => g.rows.offset(g.rows.indexAt(y + g.rows.size(g.rows.indexAt(y)) / 2))
  const x = sx(r.x)
  const y = sy(r.y)
  if (moving) return { ...r, x, y }
  return { x, y, w: Math.max(8, sx(r.x + r.w) - x), h: Math.max(8, sy(r.y + r.h) - y) }
}

export function ObjectLayer(): React.JSX.Element | null {
  useSyncExternalStore(subscribeViewport, viewportTick)
  const wb = useDoc((s) => s.workbook)
  const sheetId = useDoc((s) => s.activeSheetId)
  const version = useDoc((s) => s.version)
  const selected = useObjects((s) => s.selected)
  const editing = useUi((s) => s.editing)
  const [drag, setDrag] = useState<DragState | null>(null)
  const dragRef = useRef<DragState | null>(null)
  dragRef.current = drag
  const layerRef = useRef<HTMLDivElement>(null)
  const frameRef = useRef<HTMLDivElement>(null)
  const vp = gridCtl.current?.viewport() ?? null
  const sheet = wb.getSheet(sheetId)

  // Wheel over an object scrolls the grid (forward to the canvas' own wheel handler).
  useEffect(() => {
    const el = layerRef.current
    if (!el) return
    const onWheel = (e: WheelEvent) => {
      const canvas = el.parentElement?.querySelector<HTMLCanvasElement>('.grid-overlay')
      if (!canvas || e.target === canvas) return
      e.preventDefault()
      canvas.dispatchEvent(new WheelEvent('wheel', e))
    }
    el.addEventListener('wheel', onWheel, { passive: false })
    return () => el.removeEventListener('wheel', onWheel)
  })

  /** Abandon a move/resize: nothing is committed. */
  const cancelDrag = useCallback(() => {
    const d = dragRef.current
    if (!d) return
    dragRef.current = null
    try {
      d.target.releasePointerCapture(d.pointerId)
    } catch {
      /* already released */
    }
    setDrag(null)
  }, [])

  // Keys go to the selected object even when focus is back on the grid (e.g. after a dialog).
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape' && dragRef.current) {
        e.preventDefault()
        e.stopPropagation()
        cancelDrag()
        return
      }
      if (useUi.getState().editing || useUi.getState().dialog) return
      if (useDoc.getState().workbook.getSheet(useDoc.getState().activeSheetId)?.props.chartSheet) return // ChartSheetView
      const t = e.target as HTMLElement | null
      const fromGrid = !t || t === document.body || !!t.classList?.contains('grid-focus-sink') || !!t.closest?.('.obj-focus')
      if (!fromGrid) return
      const sel = useObjects.getState().selected
      if (!sel || sel.sheetId !== useDoc.getState().activeSheetId) {
        // Paste a cut/copied object with nothing selected (the cell clipboard is cleared by copyObject).
        if (useObjects.getState().clipboard && modKey(e) && !e.altKey && !e.shiftKey && e.key.toLowerCase() === 'v') {
          e.preventDefault()
          e.stopPropagation()
          run('edit.paste')
        }
        return
      }
      if (objectKeyDown(e, sel.sheetId, sel.id, sel.kind)) frameRef.current?.focus({ preventScroll: true })
    }
    window.addEventListener('keydown', onKey, true)
    return () => window.removeEventListener('keydown', onKey, true)
  }, [cancelDrag])

  const isSel = (id: string) => !!selected && selected.sheetId === sheetId && selected.id === id

  useEffect(() => {
    if (selected && selected.sheetId === sheetId && !useUi.getState().editing) frameRef.current?.focus({ preventScroll: true })
  }, [selected, sheetId])

  const commitDrag = useCallback((d: DragState) => {
    const v = gridCtl.current?.viewport()
    if (!v || !d.moved) return
    const g = v.geom
    const anchor = rectToAnchor(d.rect, g.cols, g.rows, g.zoom)
    setObjectAnchors(useDoc.getState().workbook, useDoc.getState().activeSheetId, new Map([[d.id, anchor]]), { label: d.mode === 'move' ? 'Move object' : 'Resize object' })
  }, [])

  if (!vp || !sheet || sheet.props.chartSheet) return null
  const objs = sheetObjects(wb, sheetId)
  if (!objs.length) return <div className="objects-layer" ref={layerRef} />
  const g = vp.geom
  const rectOf = (o: ChartDef | ImageDef): PxRect => (drag && drag.id === o.id ? drag.rect : anchorRect(o.anchor, g.cols, g.rows, g.zoom))

  const onPointerDown = (e: React.PointerEvent, kind: 'chart' | 'image', o: ChartDef | ImageDef, mode: DragState['mode'] = 'move') => {
    if (e.button !== 0 && e.button !== 2) return
    e.stopPropagation()
    e.preventDefault()
    useUi.getState().set({ menu: null })
    if (useUi.getState().editing) return
    useObjects.getState().select({ sheetId, id: o.id, kind })
    frameRef.current?.focus({ preventScroll: true })
    if (e.button === 2 || refusal('object.move')) return
    const target = e.currentTarget as HTMLElement
    target.setPointerCapture(e.pointerId)
    const r = anchorRect(o.anchor, g.cols, g.rows, g.zoom)
    const d = { id: o.id, mode, startX: e.clientX, startY: e.clientY, orig: r, rect: r, moved: false, keepAspect: kind === 'image', target, pointerId: e.pointerId }
    dragRef.current = d
    setDrag(d)
  }
  const onPointerMove = (e: React.PointerEvent) => {
    const d = dragRef.current
    if (!d) return
    const dx = e.clientX - d.startX
    const dy = e.clientY - d.startY
    if (!d.moved && Math.abs(dx) < 3 && Math.abs(dy) < 3) return
    let rect: PxRect
    if (d.mode === 'move') rect = { ...d.orig, x: Math.max(0, d.orig.x + dx), y: Math.max(0, d.orig.y + dy) }
    else rect = resizeRect(d.orig, d.mode, dx, dy, d.keepAspect !== e.shiftKey)
    if (e.altKey) rect = snapToCells(vp, rect, d.mode === 'move')
    const next = { ...d, rect, moved: true }
    dragRef.current = next
    setDrag(next)
  }
  const onPointerUp = (e: React.PointerEvent) => {
    const d = dragRef.current
    dragRef.current = null
    try {
      ;(e.currentTarget as HTMLElement).releasePointerCapture(e.pointerId)
    } catch {
      /* not captured */
    }
    setDrag(null)
    if (d) commitDrag(d)
  }
  // The OS took the pointer away (or capture was lost): abandon without committing.
  const pointerHandlers = { onPointerMove, onPointerUp, onPointerCancel: cancelDrag, onLostPointerCapture: () => dragRef.current && cancelDrag() }

  const paneList = panes(vp)
  const renderPane = (pane: Pane, i: number) => {
    const items: React.ReactNode[] = []
    for (const { kind, obj } of objs) {
      const r = rectOf(obj)
      if (r.w < 1 || r.h < 1) continue
      const at = placeInPanes(vp, r).find((p) => p.index === i)
      if (!at) continue
      const { x, y } = at
      const common = {
        className: `obj obj-${kind}${isSel(obj.id) ? ' selected' : ''}${drag?.id === obj.id && drag.moved ? ' dragging' : ''}`,
        style: { left: x, top: y, width: r.w, height: r.h },
        onPointerDown: (e: React.PointerEvent) => onPointerDown(e, kind, obj),
        ...pointerHandlers,
        onDoubleClick: (e: React.MouseEvent) => e.stopPropagation(),
        onContextMenu: (e: React.MouseEvent) => {
          e.preventDefault()
          e.stopPropagation()
          useObjects.getState().select({ sheetId, id: obj.id, kind })
          openMenu(e.clientX, e.clientY, objectMenu(sheetId, obj.id, kind))
        }
      }
      if (kind === 'chart') {
        const c = obj as ChartDef
        items.push(
          <div key={obj.id} {...common}>
            <ChartObject wb={wb} sheetId={sheetId} chart={c} pxWidth={r.w} pxHeight={r.h} zoom={g.zoom} version={version} selected={isSel(obj.id) && !editing} />
          </div>
        )
      } else {
        const im = obj as ImageDef
        items.push(
          <div key={obj.id} {...common}>
            <img src={im.src} alt={im.alt ?? im.name ?? 'Picture'} draggable={false} />
          </div>
        )
      }
    }
    return (
      <div key={i} className="obj-pane" style={{ left: pane.clip.x, top: pane.clip.y, width: pane.clip.w, height: pane.clip.h }}>
        {items}
      </div>
    )
  }

  // Selection frame + handles: drawn in every pane the object shows in, with that pane's scroll
  // transform and clip (an object spanning a frozen split gets its frame split the same way).
  const selObj = selected && selected.sheetId === sheetId ? objs.find((o) => o.obj.id === selected.id) : undefined
  const showFrame = !!selObj && !editing
  // The buttons beside a chart show once, in the pane its right edge is in.
  const buttonsPane = selObj?.kind === 'chart' ? (() => { const r = rectOf(selObj.obj), at = placeInPanes(vp, r); return at.length ? at[at.length - 1].index : -1 })() : -1
  const frames = (pane: Pane, i: number) => {
    if (!selObj) return null
    const o = selObj.obj
    const r = rectOf(o)
    const at = placeInPanes(vp, r, 6).find((p) => p.index === i)
    if (!at) return null
    const { x, y } = at
    return (
      <div key={'f' + i} className="obj-sel-pane" style={{ left: pane.clip.x, top: pane.clip.y, width: pane.clip.w, height: pane.clip.h }}>
        <div className="obj-frame" data-pane={i} style={{ left: x, top: y, width: r.w, height: r.h }}>
          {HANDLES.map((h) => (
            <span key={h} className={`obj-handle h-${h}`} onPointerDown={(e) => onPointerDown(e, selObj.kind, o, h)} {...pointerHandlers} />
          ))}
          {selObj.kind === 'chart' && !drag && i === buttonsPane && <ChartButtons />}
        </div>
      </div>
    )
  }

  return (
    <div className="objects-layer" ref={layerRef}>
      {paneList.map(renderPane)}
      {showFrame && paneList.map(frames)}
      {showFrame && (
        <div ref={frameRef} className="obj-focus" tabIndex={-1} role="group" aria-label={selObj!.kind === 'chart' ? 'Selected chart' : 'Selected picture'} />
      )}
    </div>
  )
}

/** Escape from an object back to the cells. */
export function leaveObject(): void {
  useObjects.getState().select(null)
  focusGrid()
}
