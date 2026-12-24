/**
 * Drawing objects (charts, pictures, shapes, controls) over the grid canvas.
 *
 * Objects live in sheet coordinates (anchored to cells). Each grid pane (frozen corner, frozen rows,
 * frozen columns, scrolling area) gets a clipped container that is moved as a whole when scrolling,
 * so the objects in it are not touched, and objects split across frozen panes exactly like cells do.
 * Frames and handles are drawn on a layer of their own. While something is dragged the sheet shows
 * what the command will make of it (commands/objects.ts planChanges), and nothing is changed until
 * the pointer is released.
 */
import { useCallback, useEffect, useMemo, useRef, useState, useSyncExternalStore } from 'react'
import { planChanges, withEdits, type ObjectChange } from '@core/commands/objects'
import { hasLive, NO_LIVE } from '@core/shapes/live'
import { boundsOf, placeAll, type Placed } from '@core/shapes/place'
import type { ShapeContext } from '@core/shapes/render'
import type { ShapeDef, ShapeText } from '@core/shapes/types'
import { objectsCmd as objects } from '../host/cmd'
import { hostFor } from '../host/current'
import { useDoc } from '../state/doc'
import { refusal } from '../protection/guard'
import { modKey, useUi } from '../state/ui'
import { runMacro } from '../automate/automateActions'
import { focusGrid, gridCtl, subscribeViewport, viewportTick } from '../grid/controller'
import { usePane } from '../grid/panes'
import { cellRect, panes, type Pane, type Viewport } from '../grid/layout'
import { followHyperlink } from '../commands/actions'
import { run } from '../commands/registry'
import { openMenu } from '../menus/menus'
import { ChartButtons } from '../charts/ChartButtons'
import { clickControl, ComboList, MACRO_NOTE, pressControl } from './ControlUse'
import { dragged, type Drag, type Dragged, type Grip } from './drag'
import { DrawSurface } from './DrawSurface'
import { Frame, Guides, Sites } from './Frames'
import { fitText } from './measure'
import { selectionMenu } from './objectActions'
import { duplicateSelected, editText, hasText, isFixed, objectKeyDown } from './objectEdit'
import { ObjectItem } from './ObjectItem'
import { paneShift, placeInPanes } from './placement'
import { axesAt1, makeScene, sceneOf, toSheet, touches } from './scene'
import { inSlicer } from '../slicers/slicerActions'
import { useObjects } from './state'
import { useLive, usePictures } from './useLive'
import './objects.css'

/** Px the coordinates of a pane start before what shows: they stay the same over long ways. */
const TILE = 4000
/** What is a little outside is drawn already; what shows is looked up again after this many px. */
const STEP = 400
const NOTHING: Placed[] = []

const overs = new WeakMap<readonly Placed[], Set<string>>()
/** Objects without a fill whose middle is over another object: that one is behind their text, not the sheet. */
function overOf(items: readonly Placed[]): Set<string> {
  let out = overs.get(items)
  if (out) return out
  overs.set(items, (out = new Set()))
  const solid: Placed['place'][] = []
  for (const p of items) {
    if (p.hidden) continue
    const s = p.ref.kind === 'shape' ? p.ref.obj : null, filled = !s || (!!s.fill && !s.fill.none), { x, y, w, h } = p.place, cx = x + w / 2, cy = y + h / 2
    if (filled) solid.push(p.place)
    else if (solid.some((b) => cx > b.x && cx < b.x + b.w && cy > b.y && cy < b.y + b.h)) out.add(p.ref.obj.id)
  }
  return out
}

export function ObjectLayer(): React.JSX.Element | null {
  useSyncExternalStore(subscribeViewport, viewportTick)
  // Split panes: each shows the objects, the active one has the keys and the text being typed.
  const { ctl, active } = usePane()
  const wb = useDoc((s) => s.workbook), sheetId = useDoc((s) => s.activeSheetId), version = useDoc((s) => s.version)
  const selected = useObjects((s) => s.selected), ids = useObjects((s) => s.ids), tool = useObjects((s) => s.tool), editing = useObjects((s) => s.editing)
  const cellEdit = useUi((s) => !!s.editing)
  const [shown, setShown] = useState<{ d: Dragged; base: unknown[]; grip: Grip } | null>(null), [sites, setSites] = useState<Dragged['sites'] | null>(null), [combo, setCombo] = useState<string | null>(null)
  const layer = useRef<HTMLDivElement>(null), focus = useRef<HTMLDivElement>(null), stopDrag = useRef<(() => void) | null>(null)
  const sheet = wb.getSheet(sheetId), theme = wb.theme, slicerStyles = wb.props.slicerStyles
  const live = useLive(wb, sheet, version), pictures = usePictures(wb, sheet, version)
  const ctx = useMemo<ShapeContext>(() => ({ theme: theme.colors, font: theme.minor, onSheet: true, styles: slicerStyles }), [theme.colors, theme.minor, slicerStyles])
  const liveCtx = useMemo<ShapeContext>(() => ({ ...ctx, linked: (ref) => live.texts[ref] }), [ctx, live])

  // Wheel over an object scrolls the grid (forward to the canvas' own wheel handler).
  useEffect(() => {
    const el = layer.current
    if (!el) return
    const onWheel = (e: WheelEvent) => {
      const list = (e.target as Element).closest?.('[data-part="list"], .obj-combo')
      if (list && !e.ctrlKey && list.scrollHeight > list.clientHeight) return
      if ((e.deltaX || e.shiftKey) && !e.ctrlKey && (e.target as Element).closest?.('[data-part="strip"]')) return // timelines
      e.preventDefault()
      canvasOf(el)?.dispatchEvent(new WheelEvent('wheel', e))
    }
    el.addEventListener('wheel', onWheel, { passive: false })
    return () => el.removeEventListener('wheel', onWheel)
  })

  // Keys go to the selected objects even when focus is back on the grid (e.g. after a dialog).
  useEffect(() => {
    if (!active) return
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape' && stopDrag.current) { e.preventDefault(); e.stopPropagation(); stopDrag.current(); return }
      if (useUi.getState().editing || useUi.getState().dialog || useObjects.getState().tool) return
      const doc = useDoc.getState()
      if (doc.workbook.getSheet(doc.activeSheetId)?.props.chartSheet) return // ChartSheetView
      const t = e.target as HTMLElement | null
      if (t && t !== document.body && !t.classList?.contains('grid-focus-sink') && !t.closest?.('.obj-focus')) return
      const sel = useObjects.getState().selected
      if (!sel || sel.sheetId !== doc.activeSheetId) {
        // Paste cut/copied objects with nothing selected (the cell clipboard is cleared by copying them).
        if (useObjects.getState().clipboard && modKey(e) && !e.altKey && !e.shiftKey && e.key.toLowerCase() === 'v') { e.preventDefault(); e.stopPropagation(); run('edit.paste') }
        return
      }
      if (objectKeyDown(e, sel.sheetId)) focus.current?.focus({ preventScroll: true })
    }
    window.addEventListener('keydown', onKey, true)
    return () => window.removeEventListener('keydown', onKey, true)
  }, [active])
  useEffect(() => {
    if (active && selected && selected.sheetId === sheetId && !useUi.getState().editing && !useObjects.getState().editing && !inSlicer(selected.id)) focus.current?.focus({ preventScroll: true })
  }, [selected, sheetId, editing, active])
  useEffect(() => () => stopDrag.current?.(), [sheetId, wb])

  const onText = useCallback((s: ShapeDef, text: ShapeText) => {
    const d = useDoc.getState(), sh = d.workbook.getSheet(sheetId), vp = ctl.current?.viewport()
    if (!sh || d.workbook !== wb) return
    // Captions of controls were edited with insets of their own.
    const own: ShapeText = s.control ? { ...s.text, paras: text.paras } : text
    const place = vp && placeAll(sh.props, axesAt1(sh, vp.geom)).find((p) => p.ref.obj.id === s.id)?.place
    const fit = place && !s.control ? fitText(s, own, place, { theme: d.workbook.theme.colors, font: d.workbook.theme.minor }) : { text: own }
    objects.updateObjects(wb, sheetId, [{ id: s.id, set: { text: fit.text }, ...(fit.size && place && (fit.size.w !== place.w || fit.size.h !== place.h) ? { place: { x: place.x - (own.wrap === false && own.paras[0]?.align === 'center' ? (fit.size.w - place.w) / 2 : 0), ...fit.size } } : {}) }], { label: 'Edit text' })
  }, [wb, sheetId])

  const vp = ctl.current?.viewport() ?? null
  if (!vp || !sheet || sheet.props.chartSheet) return null
  const g = vp.geom, zoom = g.zoom, props = sheet.props
  const base = [props.charts, props.images, props.shapes], preview = shown && shown.base.every((b, i) => b === base[i]) ? shown : null

  // What is drawn: the sheet's objects, or what the drag makes of them.
  const scene = sceneOf(props, g)
  let now = scene
  if (preview && !preview.d.copy && preview.d.changes.length) try { now = makeScene(withEdits(props, planChanges(props, axesAt1(sheet, g), preview.d.changes)), g) } catch { /* gone meanwhile */ }
  if (!scene.items.length && !tool) return <div className="objects-layer" ref={layer} />

  const mine = selected && selected.sheetId === sheetId ? ids.filter((id) => now.byId.has(id)) : [], set = new Set(mine), single = mine.length === 1 ? mine[0] : null
  const viewNow = () => ctl.current!.viewport()!
  const local = (e: { clientX: number; clientY: number }) => { const r = layer.current!.getBoundingClientRect(); return toSheet(viewNow(), axesAt1(sheet, viewNow().geom), e.clientX - r.left, e.clientY - r.top) }
  const at1 = () => new Map(placeAll(props, axesAt1(sheet, g)).map((p) => [p.ref.obj.id, p]))

  /** The object a click on `id` means: the outermost group, or a member once its group is selected. */
  const meant = (id: string): string => {
    const chain = [...(scene.byId.get(id)?.groups ?? []), id], first = chain.findIndex((x) => set.has(x)), lead = selected && scene.byId.get(selected.id)
    if (first >= 0) return chain[first]
    // A sibling of a member that is selected.
    const inside = lead?.groups.at(-1), i = inside === undefined ? -1 : chain.indexOf(inside)
    return i >= 0 ? chain[i + 1] ?? id : chain[0]
  }
  const pick = (id: string, more: boolean) => {
    const p = scene.byId.get(id)!, lead = selected && scene.byId.get(selected.id), level = p.groups.at(-1) === lead?.groups.at(-1)
    useObjects.getState().select({ sheetId, id, kind: p.ref.kind }, more && level ? [...mine.filter((x) => x !== id), id] : [id])
  }
  const drop = (id: string) => { const left = mine.filter((x) => x !== id), last = left.at(-1); useObjects.getState().select(last ? { sheetId, id: last, kind: scene.byId.get(last)!.ref.kind } : null, left) }

  const startDrag = (e: React.PointerEvent, grip: Grip, lead: string, moving: readonly string[], still: (u: PointerEvent) => void) => {
    const d: Drag = { grip, lead, ids: moving, from: local(e), items: at1() }, x0 = e.clientX, y0 = e.clientY
    const seen = () => { const r = layer.current!.getBoundingClientRect(), v = viewNow(), a = axesAt1(sheet, v.geom), from = toSheet(v, a, v.geom.headerW, v.geom.headerH), to = toSheet(v, a, r.width, r.height); return { x: from.x, y: from.y, w: to.x - from.x, h: to.y - from.y } }
    let moved = false, last: { clientX: number; clientY: number; shiftKey: boolean; altKey: boolean; ctrlKey: boolean; metaKey: boolean } = e, timer = 0
    const result = () => dragged(d, local(last), { shift: last.shiftKey, alt: last.altKey, mod: modKey(last) }, axesAt1(sheet, viewNow().geom), viewNow().geom.zoom, seen())
    const draw = () => { const r = result(); setShown({ d: r, base, grip }); setSites(r.sites ?? null) }
    const move = (m: PointerEvent) => {
      last = m
      if (!moved && Math.abs(m.clientX - x0) < 3 && Math.abs(m.clientY - y0) < 3) return
      moved = true
      draw()
      // At the edge the sheet scrolls along.
      const r = layer.current!.getBoundingClientRect(), v = viewNow().geom, over = (p: number, a: number, b: number) => (p < a ? p - a : p > b ? p - b : 0), dx = over(m.clientX, r.left + v.headerW, r.right - 4), dy = over(m.clientY, r.top + v.headerH, r.bottom - 4)
      window.clearInterval(timer)
      if (dx || dy) timer = window.setInterval(() => { canvasOf(layer.current!)?.dispatchEvent(new WheelEvent('wheel', { deltaX: Math.max(-60, Math.min(60, dx)), deltaY: Math.max(-60, Math.min(60, dy)), bubbles: false })); draw() }, 40)
    }
    const key = (k: KeyboardEvent) => { if (moved && ['Shift', 'Alt', 'Control', 'Meta'].includes(k.key)) { k.preventDefault(); last = { clientX: last.clientX, clientY: last.clientY, shiftKey: k.shiftKey, altKey: k.altKey, ctrlKey: k.ctrlKey, metaKey: k.metaKey }; draw() } }
    const end = () => {
      window.clearInterval(timer)
      window.removeEventListener('pointermove', move); window.removeEventListener('pointerup', up); window.removeEventListener('pointercancel', cancel); window.removeEventListener('keydown', key); window.removeEventListener('keyup', key)
      stopDrag.current = null
      setSites(null)
    }
    const cancel = () => { end(); setShown(null) }
    const up = (u: PointerEvent) => {
      last = u
      const r = moved ? result() : null
      end()
      if (!r) { setShown(null); still(u); return }
      if (r.copy) { setShown(null); duplicateSelected(r.copy); return }
      // On the DocumentHost the change comes back a little later: until then the sheet shows it as dragged.
      if (hostFor(wb)) { const kept = { d: { ...r, guides: undefined }, base, grip }; setShown(kept); window.setTimeout(() => setShown((s) => (s === kept ? null : s)), 1500) } else setShown(null)
      try { objects.updateObjects(wb, sheetId, r.changes as ObjectChange[], { label: grip === 'move' ? 'Move object' : grip === 'turn' ? 'Rotate' : grip.startsWith('adjust') ? 'Change form' : grip === 'start' || grip === 'end' ? 'Move connector' : 'Resize object' }) } catch { setShown(null) }
    }
    stopDrag.current = cancel
    window.addEventListener('pointermove', move); window.addEventListener('pointerup', up); window.addEventListener('pointercancel', cancel); window.addEventListener('keydown', key); window.addEventListener('keyup', key)
  }

  const onPointerDown = (e: React.PointerEvent) => {
    if (e.button !== 0 && e.button !== 2) return
    const t = e.target as Element, handle = t.closest('[data-grip]'), id = t.closest('[data-oid]')?.getAttribute('data-oid') ?? null
    if (!handle && !id) return
    e.stopPropagation()
    e.preventDefault()
    useUi.getState().set({ menu: null })
    if (useUi.getState().editing) return
    setCombo(null)
    if (handle) {
      const of = handle.getAttribute('data-for')!
      if (editing) useObjects.setState({ editing: null })
      if (e.button === 0 && !refusal('object.move') && !isFixed(of)) startDrag(e, handle.getAttribute('data-grip') as Grip, of, mine, () => {})
      focus.current?.focus({ preventScroll: true })
      return
    }
    const hit = scene.byId.get(id!)
    if (!hit) return
    const target = meant(id!), on = set.has(target), add = e.ctrlKey || e.metaKey || e.shiftKey, o = hit.ref.obj as ShapeDef
    // Controls, links and macros are used with a plain click; Ctrl+click and right-click select them.
    if (e.button === 0 && !add && !on) {
      if (hit.ref.kind === 'shape' && o.kind === 'control') { pressControl(e, sheetId, o, () => live, zoom, () => setCombo(o.id)); focusGrid(); return }
      const link = hit.ref.kind !== 'chart' && o.link, macro = hit.ref.kind !== 'chart' ? o.macro : undefined
      if (link || macro) {
        window.addEventListener('pointerup', (u) => { if ((u.target as Element)?.closest?.('[data-oid]')?.getAttribute('data-oid') !== id) return; if (link) followHyperlink(link.target); else if (!runMacro(macro!)) void useUi.getState().showMessage('Mythra Ledger', `${o.name ?? 'This object'} runs the macro “${(macro ?? '').replace(/^\[\d+\]!/, '')}”. ${MACRO_NOTE}`) }, { once: true })
        return
      }
    }
    if (!on) pick(target, add)
    else if (editing) useObjects.setState({ editing: null })
    if (!on || !editing) focus.current?.focus({ preventScroll: true })
    if (e.button === 2 || refusal('object.move') || isFixed(target)) return
    const moving = on ? mine : add && scene.byId.get(target)!.groups.at(-1) === scene.byId.get(selected?.id ?? '')?.groups.at(-1) ? [...mine, target] : [target], many = mine.length > 1
    startDrag(e, 'move', target, moving, (u) => {
      if (!on) return
      if (add) { drop(target); return }
      const parts = [...hit.groups, id!], next = parts[parts.length - 1]
      // Again on a selected group: the member under the pointer. On one of several: only that one.
      if (next !== target) pick(next, false)
      else if (many) pick(target, false)
      else if (t.closest('.obj-drawn > div:not(.mirrored), .mirrored > div') && hasText(hit.ref) && o.kind === 'shape') editText(sheetId, target, { at: { x: u.clientX, y: u.clientY } })
    })
  }

  const onDoubleClick = (e: React.MouseEvent) => {
    const id = (e.target as Element).closest('[data-oid]')?.getAttribute('data-oid'), p = id && scene.byId.get(id)
    if (!p) return
    e.stopPropagation()
    if (p.ref.kind === 'shape' && set.has(id) && !editing && hasText(p.ref)) editText(sheetId, id, { all: p.ref.obj.kind === 'control' })
    else if (p.ref.kind === 'image' && set.has(id)) useUi.getState().set({ ribbonTab: 'pictureFormat', ribbonCollapsed: false })
  }
  const onContextMenu = (e: React.MouseEvent) => {
    const id = (e.target as Element).closest('[data-oid], [data-for]'), of = id?.getAttribute('data-oid') ?? id?.getAttribute('data-for'), p = of && scene.byId.get(of)
    if (!p) return
    e.preventDefault()
    e.stopPropagation()
    const on = useObjects.getState().ids
    openMenu(e.clientX, e.clientY, selectionMenu(sheetId, on.length === 1 && scene.byId.get(on[0])?.ref.kind === 'chart' ? on[0] : undefined))
  }
  const onClick = (e: React.MouseEvent) => {
    const id = (e.target as Element).closest('[data-oid]')?.getAttribute('data-oid'), p = id && scene.byId.get(id)
    if (p && p.ref.kind === 'shape' && p.ref.obj.control && !set.has(id)) clickControl(e, sheetId, p.ref.obj)
  }

  const over = overOf(now.items)
  const list = panes(vp), dragging = preview ? new Set(preview.d.changes.map((c) => c.id)) : null, usesCells = hasLive(sheet)
  const originOf = (pane: Pane) => {
    const { tx, ty } = paneShift(vp, pane), left = pane.clip.x - tx, top = pane.clip.y - ty
    return { ox: Math.max(0, Math.floor(left / TILE - 1)) * TILE, oy: Math.max(0, Math.floor(top / TILE - 1)) * TILE, left, top }
  }
  const renderPane = (pane: Pane, i: number) => {
    const { ox, oy, left, top } = originOf(pane), x = Math.floor(left / STEP) * STEP, y = Math.floor(top / STEP) * STEP
    const view = { x, y, w: pane.clip.w + STEP, h: pane.clip.h + STEP }
    const items = now.items.filter((p) => !p.hidden && !(p.ref.kind === 'shape' && p.ref.obj.kind === 'group') && (touches(p, view) || editing?.id === p.ref.obj.id))
    return (
      <div key={pane.page ? `${pane.page.row},${pane.page.col}` : `${pane.frozenRows}${pane.frozenCols}`} className="obj-pane" data-pane={i} style={{ left: pane.clip.x, top: pane.clip.y, width: pane.clip.w, height: pane.clip.h }}>
        <div className="obj-shift" style={{ transform: `translate(${ox - left}px,${oy - top}px)` }}>
          {items.map((p) => {
            const o = p.ref.obj, id = o.id, uses = p.ref.kind === 'shape' && usesCells && (!!p.ref.obj.textLink || !!p.ref.obj.control || !!p.ref.obj.slicer)
            return <ObjectItem key={id} wb={wb} sheetId={sheetId} item={p} zoom={zoom} ox={ox} oy={oy} version={version} open={!over.has(id)} ctx={uses ? liveCtx : ctx} live={uses ? live : NO_LIVE} cells={p.ref.kind === 'image' && p.ref.obj.source ? pictures[p.ref.obj.source] : undefined}
              chosen={single === id && !cellEdit && !preview} selected={set.has(id)} dragging={!!dragging?.has(id)} editing={active && editing?.id === id && editing.sheetId === sheetId ? editing : null} onText={onText} />
          })}
        </div>
      </div>
    )
  }

  // Frames and handles: in every pane the object shows in, with that pane's clip (an object
  // spanning a frozen split gets its frame split the same way).
  const showFrames = mine.length > 0 && !cellEdit
  const placed = showFrames ? mine.map((id) => now.byId.get(id)!) : NOTHING, parents = showFrames && single ? now.byId.get(single)!.groups.map((id) => now.byId.get(id)!) : NOTHING
  // The buttons beside a chart show once, in the pane its right edge is in.
  const buttons = single && !preview && placed[0]?.ref.kind === 'chart' ? placeInPanes(vp, placed[0].place).at(-1)?.index ?? -1 : -1
  const copies = preview?.d.copy ? mine.map((id) => { const p = now.byId.get(id)!; return { ...p, place: { ...p.place, x: p.place.x + preview.d.copy!.x * zoom, y: p.place.y + preview.d.copy!.y * zoom } } }) : NOTHING
  /** From px of the sheet at zoom 1 to those the objects are drawn at. */
  const onSheet = (x: number, y: number) => { const a = axesAt1(sheet, g), one = (v: number, own: typeof a.cols, axis: typeof g.cols) => { const i = own.indexAt(Math.max(0, v)); return axis.offset(i) + (v - own.offset(i)) * zoom }; return { x: one(x, a.cols, g.cols), y: one(y, a.rows, g.rows) } }
  const frames = (pane: Pane, i: number) => {
    const { left, top } = originOf(pane), sited = sites && now.byId.get(sites.id)
    const inside = (p: Placed) => { const b = boundsOf(p.place); return b.x - 30 < left + pane.clip.w && b.y - 30 < top + pane.clip.h && b.x + b.w + 30 > left && b.y + b.h + 30 > top }
    return (
      <div key={'f' + i} className="obj-sel-pane" style={{ left: pane.clip.x, top: pane.clip.y, width: pane.clip.w, height: pane.clip.h }}>
        {parents.filter(inside).map((p) => <Frame key={p.ref.obj.id} item={p} ox={left} oy={top} zoom={zoom} quiet />)}
        {placed.filter(inside).map((p) => <Frame key={p.ref.obj.id} item={p} ox={left} oy={top} zoom={zoom}>{i === buttons && <ChartButtons />}</Frame>)}
        {copies.filter(inside).map((p) => <Frame key={'c' + p.ref.obj.id} item={p} ox={left} oy={top} zoom={zoom} quiet />)}
        {preview?.d.guides && <Guides guides={preview.d.guides} at={onSheet} ox={left} oy={top} />}
        {sited && <Sites item={sited} ox={left} oy={top} zoom={zoom} hit={sites.hit} />}
      </div>
    )
  }
  const open = combo ? now.byId.get(combo) : undefined, openAt = open && placeInPanes(vp, open.place).at(-1)
  const screen = (p: { x: number; y: number }) => screenOf(vp, axesAt1(sheet, g), p)

  return (
    <div className="objects-layer" ref={layer} onPointerDown={onPointerDown} onDoubleClick={onDoubleClick} onContextMenu={onContextMenu} onClick={onClick} onMouseDown={(e) => { if (!(e.target as Element).closest('[contenteditable], .chart-buttons, input, textarea')) e.preventDefault() }}>
      {list.map(renderPane)}
      {(showFrames || sites) && list.map(frames)}
      {open && openAt && open.ref.kind === 'shape' && <ComboList sheetId={sheetId} shape={open.ref.obj} live={live} zoom={zoom} style={{ left: openAt.pane.clip.x + openAt.x, top: openAt.pane.clip.y + openAt.y + open.place.h, width: open.place.w }} onClose={() => setCombo(null)} />}
      {tool && !cellEdit && <DrawSurface key={tool.label} tool={tool} vp={() => ctl.current?.viewport() ?? null} axes={() => axesAt1(sheet, viewNow().geom)} items={() => at1().values()} screen={screen} onSites={(s) => setSites(s)} />}
      {showFrames && active && <div ref={focus} className="obj-focus" tabIndex={-1} role="group" aria-label={focusLabel(placed)} />}
    </div>
  )
}

const canvasOf = (el: Element): HTMLCanvasElement | null | undefined => el.parentElement?.querySelector<HTMLCanvasElement>('.grid-overlay')
function focusLabel(placed: readonly Placed[]): string {
  const p = placed[0]
  if (placed.length > 1) return `${placed.length} selected objects`
  return `Selected ${p.ref.kind === 'chart' ? 'chart' : p.ref.kind === 'image' ? 'picture' : p.ref.obj.name ?? 'shape'}`
}
/** A place on the sheet (px at zoom 1) in the grid's box; the scrolling part counts for what is not frozen. */
function screenOf(vp: Viewport, at1: ReturnType<typeof axesAt1>, p: { x: number; y: number }): { x: number; y: number } {
  const g = vp.geom, col = at1.cols.indexAt(Math.max(0, p.x)), row = at1.rows.indexAt(Math.max(0, p.y))
  if (g.pages) { const r = cellRect(vp, row, col); return { x: r.x + (p.x - at1.cols.offset(col)) * g.zoom, y: r.y + (p.y - at1.rows.offset(row)) * g.zoom } }
  const { tx, ty } = paneShift(vp, { frozenRows: row < g.frozenRows, frozenCols: col < g.frozenCols })
  return { x: g.cols.offset(col) + (p.x - at1.cols.offset(col)) * g.zoom + tx, y: g.rows.offset(row) + (p.y - at1.rows.offset(row)) * g.zoom + ty }
}
