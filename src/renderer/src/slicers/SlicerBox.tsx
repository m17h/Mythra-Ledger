/**
 * A slicer or timeline on the sheet. It looks as core/slicers/render.ts draws it (print uses the same
 * pieces); here it scrolls, and is used with the pointer and the keys. A press on an item both
 * selects the slicer and filters; its edge and header move it like any object.
 */
import { memo, useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react'
import type { ShapeContext } from '@core/shapes/render'
import type { ShapeDef } from '@core/shapes/types'
import { captionOf, faceCss, gridRows, headHtml, itemAt, itemsHtml, kindOfView, offHtml, periodHtml, rowTop, slicerGrid, timelineGrid, timelineStart, unitsHtml } from '@core/slicers/render'
import type { SlicerData } from '@core/slicers/state'
import type { SlicerView } from '@core/slicers/types'
import { openMenu } from '../menus/menus'
import { objectKeyDown } from '../objects/objectEdit'
import { useObjects } from '../objects/state'
import { modKey, useUi } from '../state/ui'
import { choose, levelItems, showLevel, toggleMulti, useSlicerUi } from './slicerActions'
import './slicers.css'

interface Props { sheetId: string; shape: ShapeDef; view: SlicerView; data?: SlicerData; w: number; h: number; zoom: number; ctx: ShapeContext; selected: boolean }

/** "a:b;c:d" as React wants it. */
const styleOf = (css: string): React.CSSProperties => Object.fromEntries(css.split(';').flatMap((x) => { const i = x.indexOf(':'); return i < 0 ? [] : [[x.slice(0, i).trim().replace(/-([a-z])/g, (_, c: string) => c.toUpperCase()), x.slice(i + 1)]] }))
const BAR = 12
const EMPTY: SlicerData = { title: '', filtered: false, items: [] }
const raw = (html: string) => ({ dangerouslySetInnerHTML: { __html: html } })
const partOf = (e: { target: EventTarget | null }) => (e.target as Element | null)?.closest?.('[data-part]')?.getAttribute('data-part') ?? ''

type Range = [number, number]
/** What the sheet will show once the choice went through. */
type Pending = { items?: Set<number>; toggle?: boolean; units?: Range }

export const SlicerBox = memo(function SlicerBox({ sheetId, shape, view, data = EMPTY, w, h, zoom, ctx, selected }: Props): React.JSX.Element {
  const id = shape.id, kind = kindOfView(view), line = kind === 'timeline', multi = useSlicerUi((s) => s.multi.has(id))
  const scroller = useRef<HTMLDivElement>(null), anchor = useRef(0), dom = `slc-${id}`
  const [active, setActive] = useState(-1), [pending, setPending] = useState<Pending | null>(null), [win, setWin] = useState<Range>([0, 0])
  const count = line ? 0 : data.items.length
  const grid = useMemo(() => (line ? null : slicerGrid(view, count, w, h, BAR)), [line, view, count, w, h])
  const strip = useMemo(() => (line ? timelineGrid(view, data, w, h) : null), [line, view, data, w, h])
  const box = grid?.box ?? strip?.box, size = grid ? grid.box.h : box?.w ?? 0, all = strip ? strip.units.count : count

  // Until the new data is there, it shows what was chosen.
  useEffect(() => setPending(null), [data])
  useEffect(() => { if (!pending) return; const t = window.setTimeout(() => setPending(null), 1500); return () => window.clearTimeout(t) }, [pending])
  const shown = useMemo((): SlicerData => {
    if (!pending) return data
    if (pending.units && strip) return { ...data, filtered: true, line: { ...data.line!, from: strip.units.start(pending.units[0]), to: strip.units.end(pending.units[1]) } }
    const has = pending.items
    return has ? { ...data, filtered: true, items: data.items.map((x, i) => ({ ...x, on: pending.toggle ? x.on !== has.has(i) : has.has(i) })) } : data
  }, [data, pending, strip])

  // Only what shows is there, and a screen more on both sides.
  const look = (el: HTMLElement) => { const at = line ? el.scrollLeft : el.scrollTop; setWin((now) => (at >= now[0] + (now[0] > 0 ? size / 2 : 0) && at + size <= now[1] - size / 2 ? now : [Math.max(0, at - size), at + 2 * size])) }
  const level = strip?.units.level, left = useRef<number | null>(null)
  useLayoutEffect(() => {
    const el = scroller.current
    if (!el) return
    if (strip) el.scrollLeft = left.current !== null ? strip.units.of(left.current) * strip.unit : timelineStart(view, data, strip)
    look(el)
  }, [level, strip?.units.count, strip?.box.w, grid?.total, grid?.box.h]) // eslint-disable-line react-hooks/exhaustive-deps

  const show = (i: number) => {
    const el = scroller.current
    if (!el || i < 0) return
    const [a, b] = strip ? [i * strip.unit, strip.unit] : [rowTop(grid!, i), grid!.rowH], now = line ? el.scrollLeft : el.scrollTop
    const to = a < now ? a : a + b > now + size ? a + b - size : now
    if (line) el.scrollLeft = to; else el.scrollTop = to
  }
  const range = (a: number, b: number): Range => [Math.min(a, b), Math.max(a, b)]
  const commit = (r: Range, toggle: boolean) => {
    if (strip) { setPending({ units: r }); void choose(sheetId, id, { from: strip.units.start(r[0]), to: strip.units.end(r[1]) }); return }
    const list = data.items.slice(r[0], r[1] + 1).map((x) => x.label)
    if (list.length) void choose(sheetId, id, { items: list, toggle })
  }
  const preview = (r: Range, toggle: boolean) => setPending(strip ? { units: r } : { items: new Set(Array.from({ length: r[1] - r[0] + 1 }, (_, k) => r[0] + k)), toggle })
  const chosen = (): Range | null => (strip && data.line?.from !== undefined ? [strip.units.of(data.line.from), strip.units.of(data.line.to!)] : null)
  const atPoint = (m: { clientX: number; clientY: number }): number => {
    const el = scroller.current!, r = el.getBoundingClientRect(), x = (m.clientX - r.left) / zoom + el.scrollLeft, y = (m.clientY - r.top) / zoom + el.scrollTop
    return strip ? Math.max(0, Math.min(all - 1, Math.floor(x / strip.unit))) : itemAt(grid!, x, y, all)
  }

  const take = () => {
    // The focus comes first: selecting the object would otherwise take it.
    scroller.current?.focus({ preventScroll: true })
    if (!selected || useObjects.getState().ids.length !== 1) useObjects.getState().select({ sheetId, id, kind: 'shape' })
  }
  const onPointerDown = (e: React.PointerEvent) => {
    if (e.button !== 0 || useUi.getState().editing) return
    const part = partOf(e), m = /^(item|unit):(\d+)$/.exec(part)
    if (!m && !['multi', 'clear', 'level', 'from', 'to'].includes(part)) {
      // Scroll bars work without selecting; the rest is the object itself.
      if ((e.target as Element).classList.contains('slicer-scroll')) e.stopPropagation()
      return
    }
    e.stopPropagation()
    e.preventDefault()
    useUi.getState().set({ menu: null })
    take()
    if (!m && part !== 'from' && part !== 'to') return // the buttons answer to the click
    if (data.off) return
    const now = chosen(), start = m ? Number(m[2]) : part === 'from' ? now![0] : now![1], toggle = !line && (multi || modKey(e))
    if (!(e.shiftKey && m)) anchor.current = part === 'from' ? now![1] : part === 'to' ? now![0] : start
    let to = start, last: PointerEvent | React.PointerEvent = e, timer = 0
    const draw = () => { to = atPoint(last); preview(range(anchor.current, to), toggle) }
    if (m) draw()
    const move = (u: PointerEvent) => {
      last = u
      draw()
      // Beyond the edge it scrolls along.
      const r = scroller.current!.getBoundingClientRect(), by = line ? (u.clientX < r.left ? -1 : u.clientX > r.right ? 1 : 0) : u.clientY < r.top ? -1 : u.clientY > r.bottom ? 1 : 0
      window.clearInterval(timer)
      if (by) timer = window.setInterval(() => { const el = scroller.current; if (!el) return; if (line) el.scrollLeft += by * 12; else el.scrollTop += by * 10; draw() }, 30)
    }
    const end = () => { window.clearInterval(timer); window.removeEventListener('pointermove', move); window.removeEventListener('pointerup', up); window.removeEventListener('pointercancel', cancel); window.removeEventListener('keydown', esc, true) }
    const cancel = () => { end(); setPending(null) }
    const up = () => { end(); setActive(to); commit(range(anchor.current, to), toggle) }
    const esc = (k: KeyboardEvent) => { if (k.key === 'Escape') { k.preventDefault(); k.stopPropagation(); cancel() } }
    window.addEventListener('pointermove', move); window.addEventListener('pointerup', up); window.addEventListener('pointercancel', cancel); window.addEventListener('keydown', esc, true)
  }
  const onClick = (e: React.MouseEvent) => {
    const part = partOf(e), button = (e.target as Element).closest?.('[data-part]')
    if (part === 'multi') toggleMulti(id)
    else if (part === 'clear') { if (data.filtered) void choose(sheetId, id, 'clear') }
    else if (part === 'level' && button) { const b = button.getBoundingClientRect(); openMenu(b.left, b.bottom + 1, levels()) }
    else return
    e.stopPropagation()
  }
  const levels = () => levelItems(view.level, (l) => showLevel(sheetId, id, l, strip && scroller.current ? strip.units.start(Math.min(all - 1, Math.floor(scroller.current.scrollLeft / strip.unit))) : view.scroll))

  const onKeyDown = (e: React.KeyboardEvent) => {
    const stop = () => { e.preventDefault(); e.stopPropagation() }
    if (e.altKey && !modKey(e) && !e.shiftKey && (e.code === 'KeyS' || e.code === 'KeyC')) { stop(); if (e.code === 'KeyC') void choose(sheetId, id, 'clear'); else if (!line) toggleMulti(id); return }
    if (e.key === 'Escape') { stop(); document.querySelector<HTMLElement>('.obj-focus')?.focus({ preventScroll: true }); return }
    const cols = grid?.cols ?? 1, page = grid ? Math.max(1, Math.floor(grid.box.h / (grid.rowH + 2))) * cols : Math.max(1, Math.floor(size / (strip?.unit ?? 1)))
    const by: Record<string, number> = { ArrowRight: 1, ArrowLeft: -1, ArrowDown: cols, ArrowUp: -cols, PageDown: page, PageUp: -page, Home: -all, End: all }
    const cur = active < 0 ? Math.max(0, strip ? chosen()?.[0] ?? itemOfView() : data.items.findIndex((x) => x.on)) : Math.min(active, all - 1)
    if (e.key in by && !e.altKey && all && !(modKey(e) && e.key.startsWith('Arrow'))) {
      stop()
      const next = active < 0 ? cur : Math.max(0, Math.min(all - 1, cur + by[e.key]))
      setActive(next)
      show(next)
      if (e.shiftKey && !data.off) { const r = range(anchor.current, next); preview(r, false); commit(r, false) } else anchor.current = next
      return
    }
    if ((e.key === ' ' || e.key === 'Enter') && all && !data.off) {
      stop()
      setActive(cur)
      anchor.current = cur
      const toggle = !line && (multi || modKey(e))
      preview([cur, cur], toggle)
      return commit([cur, cur], toggle)
    }
    if (e.key === 'ContextMenu' || (e.key === 'F10' && e.shiftKey)) return
    // Delete, copy, Tab to the next object …
    if (objectKeyDown(e.nativeEvent, sheetId)) document.querySelector<HTMLElement>('.obj-focus')?.focus({ preventScroll: true })
  }
  const itemOfView = () => (strip && scroller.current ? Math.floor(scroller.current.scrollLeft / strip.unit) : 0)

  const paint = ctx, face = useMemo(() => styleOf(faceCss(kind, view, paint)), [kind, view, paint])
  const head = useMemo(() => headHtml(kind, view, shown, w, paint, multi), [kind, view, shown, w, paint, multi])
  const period = useMemo(() => (strip ? periodHtml(view, shown, strip, w, paint) : ''), [strip, view, shown, w, paint])
  const body = useMemo(() => {
    const more = { id: dom, active }
    if (strip) return unitsHtml(view, shown, strip, win[0], win[1], paint, more)
    return grid && count ? itemsHtml(view, shown.items, grid, gridRows(grid, win[0], win[1] - win[0]), paint, more) : ''
  }, [strip, grid, count, view, shown, win, paint, active, dom])
  const empty = data.off && (line ? !strip : !count)
  return (
    <div className="slicer" style={face} onPointerDown={onPointerDown} onClick={onClick}>
      <div {...raw(head + period + (empty ? offHtml(data, view, w, paint, kind) : ''))} />
      {box && (
        <div
          ref={scroller} className={`slicer-scroll ${line ? 'line' : ''}`} data-part={line ? 'strip' : 'list'} tabIndex={selected ? 0 : -1} role="listbox" aria-multiselectable="true" aria-orientation={line ? 'horizontal' : 'vertical'}
          aria-label={`${captionOf(view, data)} ${kind}`} aria-disabled={!!data.off} aria-activedescendant={active >= 0 ? `${dom}-${active}` : undefined}
          style={{ left: box.x, top: box.y, width: box.w, height: box.h, ...(line ? { overflowX: view.scrollbar === false ? 'hidden' : 'auto', overflowY: 'hidden' } : { overflowX: 'hidden', overflowY: 'auto' }) }}
          onScroll={(e) => { look(e.currentTarget); if (strip) left.current = strip.units.start(Math.min(all - 1, Math.floor(e.currentTarget.scrollLeft / strip.unit))) }} onKeyDown={onKeyDown}
        >
          <div style={{ position: 'relative', width: strip ? strip.total : undefined, height: grid ? grid.total : strip!.block + strip!.blockH + 3 }} {...raw(body)} />
        </div>
      )}
    </div>
  )
})
