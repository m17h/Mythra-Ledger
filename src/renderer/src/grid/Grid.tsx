/**
 * The virtualized canvas grid: drawing, scrolling, pointer interaction,
 * keyboard focus, and DOM overlays (cell editor, validation list, tooltips).
 */
import { memo, useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState, type RefObject } from 'react'
import { MAX_COLS, MAX_ROWS, normalizeRange, type CellAddress, type RangeAddress } from '@core/model/address'
import { cmd, fillCmd, printCmd } from '../host/cmd'
const { autoFill } = fillCmd
import { useDoc } from '../state/doc'
import { useUi, modKey } from '../state/ui'
import { useSettings } from '../state/settings'
import { pageBreaksFor, pageGeometry, pagePreviewOf } from '../print/pageBreaks'
import { draggedArea, lineAt, linePx, previewCursor, previewHit, type PreviewHit } from './pagePreview'
import { buildAxes, cellRect, frozenSize, hitTest, keepScrolled, rangeRect, rowHeaderWidth, scrollExtent, scrollLimit, scrollToReveal, visibleSpan, filterButtonRect, visibleRangeBounds, onRangeBorder, type Viewport, type Hit } from './layout'
import { drawGrid, drawHeaders, LIGHT_THEME, mergeRect, type Theme } from './render'
import { drawOverlay, fillHandleRect } from './overlay'
import { filterButtonsAt, sheetFilterButtons } from './tableLook'
import { dropPivotItem, pivotDoubleClick, pivotHit, pivotPointerDown } from '../analysis/pivotGrid'
import { CfEvaluator } from './cf'
import { hostFor } from '../host/session'
import { after, docOp, docQuery } from '../host/route'
import { tileCfEvaluator } from '../host/tileCf'
import { OutlineGutter } from './OutlineGutter'
import { gridCtl, notifyViewport, paneCtls, sameViewport, type GridController } from './controller'
import { linesOf } from './sheetLines'
import { shownSplit } from '@core/commands/view'
import { activatePane, activePane, forgetVisited, joinPanes, keepScroll, lowestScroll, nextPane, PANE_NAMES, PaneContext, sameShape, savedScroll, scrolled, type PanePlace } from './panes'
import { SplitBox } from './GridPanes'
import { pointElsewhere } from '../windows/pointing'
import { useViews } from '../windows/state'
import { tellScroll } from '../windows/syncScroll'
import { onFlash, pruneFlash } from '../state/flash'
import { onCheckbox } from './checkbox'
import { drawFlash } from './flashOverlay'
import { coloredRefs } from '../formula/tokens'
import { gridKeyDown } from '../commands/keyboard'
import { beginEdit, canPoint, commitEdit, pointAt } from '../editing/session'
import { focusEditor } from '../editing/focusEditor'
import { selectCell, selectRange } from '../commands/nav'
import { expandForMerges, isWholeCols, isWholeRows } from './selection'
import { applyPainter, followHyperlink } from '../commands/actions'
import { autofitColumns, autofitRows } from './autofit'
import { cellMenu, colHeaderMenu, openMenu, rowHeaderMenu } from '../menus/menus'
import { CellEditor } from '../editing/CellEditor'
import { GridOverlays } from './GridOverlays'
import { AuditLayer } from '../audit/AuditLayer'
import { QuickAnalysisButton } from '../whatif/QuickAnalysis'
import { useAudit } from '../audit/state'
import { arrowAt, DARK_COLORS, drawAudit, layoutArrows, LIGHT_COLORS } from '../audit/draw'
import { followArrow } from '../audit/auditActions'
import { TotalsButton } from '../tables/TableTab'
import { structuredRefs, withStructured } from '../tables/structuredEdit'
import { growTables } from '../tables/growTables'
import { ChartSheetView } from '../charts/ChartSheetView'
import { ObjectLayer } from '../objects/ObjectLayer'
import { CommentLayer, hoverCard, leaveCard } from '../comments/CommentLayer'
import { Exit } from '../motion/Exit'
import { PageHeaders } from '../print/PageHeaders'
import { Scrollbar } from './Scrollbar'
import { copySelection, pasteClipboard } from '../clipboard/clipboard'
import { watchDpr } from './dpr'
import { gridAnnouncement } from './accessibility'

type Drag =
  | { kind: 'select'; anchor: CellAddress; additive: boolean; base: RangeAddress[] }
  | { kind: 'cols'; anchor: number; additive: boolean; base: RangeAddress[] }
  | { kind: 'rows'; anchor: number; additive: boolean; base: RangeAddress[] }
  | { kind: 'resizeCol'; col: number; startX: number; startSize: number; size: number }
  | { kind: 'resizeRow'; row: number; startY: number; startSize: number; size: number }
  | { kind: 'fill'; source: RangeAddress; target: RangeAddress }
  | { kind: 'move'; source: RangeAddress; grab: CellAddress; target: RangeAddress; copy: boolean }
  | { kind: 'point'; anchor: CellAddress }
  /** For a formula written in another window; `at`: the cell it was told last. */
  | { kind: 'pointElsewhere'; at: CellAddress }
  | { kind: 'page'; hit: PreviewHit; area: RangeAddress; to: number }

type Tip = { x: number; y: number; text: string }
/** Pointer-frequency tooltip state never re-renders the grid, objects or DOM overlays. */
const ResizeTip = memo(function ResizeTip({ setter }: { setter: RefObject<((tip: Tip | null) => void) | null> }): React.JSX.Element | null {
  const [tip, setTip] = useState<Tip | null>(null)
  useLayoutEffect(() => { setter.current = setTip; return () => { setter.current = null } }, [setter])
  return tip ? <div className="resize-tip" style={{ left: tip.x, top: tip.y }}>{tip.text}</div> : null
})

function readTheme(el: HTMLElement): Theme {
  const cs = getComputedStyle(el)
  const v = (name: string, fb: string) => cs.getPropertyValue(name).trim() || fb
  return {
    bg: v('--grid-bg', LIGHT_THEME.bg),
    gridline: v('--grid-line', LIGHT_THEME.gridline),
    text: v('--grid-text', LIGHT_THEME.text),
    link: v('--grid-link', LIGHT_THEME.link),
    headerBg: v('--header-bg', LIGHT_THEME.headerBg),
    headerText: v('--header-text', LIGHT_THEME.headerText),
    headerBorder: v('--header-border', LIGHT_THEME.headerBorder),
    headerSelBg: v('--header-sel-bg', LIGHT_THEME.headerSelBg),
    headerSelText: v('--header-sel-text', LIGHT_THEME.headerSelText),
    headerFullBg: v('--header-full-bg', LIGHT_THEME.headerFullBg),
    headerFullText: v('--header-full-text', LIGHT_THEME.headerFullText),
    accent: v('--accent', LIGHT_THEME.accent),
    frozenLine: v('--frozen-line', LIGHT_THEME.frozenLine),
    comment: v('--comment-mark', LIGHT_THEME.comment),
    thread: v('--thread-mark', LIGHT_THEME.thread),
    claude: v('--claude', LIGHT_THEME.claude)
  }
}

/** `place`: one pane of a split window; the row headings stand left, the column headings on top, the scrollbars right and below. */
export function Grid({ place }: { place?: PanePlace } = {}): React.JSX.Element {
  const wb = useDoc((s) => s.workbook)
  const sheetId = useDoc((s) => s.activeSheetId)
  const selection = useDoc((s) => s.selection)
  const announcement = useDoc(gridAnnouncement)
  const version = useDoc((s) => s.version)
  const layoutVersion = useDoc((s) => s.layoutVersion)
  const editing = useUi((s) => s.editing)
  const clip = useUi((s) => s.clip)
  const pointing = useViews((s) => s.pointing)
  const showFormulas = useUi((s) => s.showFormulas)
  const showGridlines = useSettings((s) => s.showGridlines)
  const painter = useUi((s) => s.painter)
  const sheet = wb.getSheet(sheetId) ?? wb.sheets[0]
  const id = place?.id ?? 'tl', active = useUi((s) => !place || activePane(sheet, s.panes[sheet.id]) === place.id)
  const placeRef = useRef(place), ownCtl = useRef<GridController | null>(null)
  placeRef.current = place
  // usedRange scans every cell: compute once per document version, not per scroll frame
  const usedMemo = useMemo(() => sheet.usedRange(), [sheet, version])

  const hostRef = useRef<HTMLDivElement>(null)
  const baseRef = useRef<HTMLCanvasElement>(null)
  const overRef = useRef<HTMLCanvasElement>(null)
  const flashRef = useRef<HTMLCanvasElement>(null)
  const lastViewport = useRef<{ sheet: typeof sheet; vp: Viewport } | null>(null)
  const sinkRef = useRef<HTMLTextAreaElement>(null)
  const [size, setSize] = useState({ w: 800, h: 500 })
  const scroll = useRef<{ x: number; y: number }>({ x: 0, y: 0 })
  const vpRef = useRef<Viewport | null>(null)
  const themeRef = useRef<Theme>(LIGHT_THEME)
  const drag = useRef<Drag | null>(null)
  const pointerSerial = useRef(0)
  const lastPointer = useRef<{ x: number; y: number; ctrl: boolean; shift: boolean } | null>(null)
  const autoScrollTimer = useRef<number | null>(null)
  const pending = useRef({ base: false, over: false, flash: false, raf: 0 })
  const antsPhase = useRef(0)
  const [, forceRender] = useState(0)
  const resizeTip = useRef<((tip: Tip | null) => void) | null>(null)
  const [cursor, setCursor] = useState('cell')
  const [scrollState, setScrollState] = useState({ x: 0, y: 0 })

  // --------------------------------------------------------------------------
  // viewport
  // --------------------------------------------------------------------------

  const computeViewport = useCallback((): Viewport => {
    const zoom = sheet.props.zoom || 1
    const { rows, cols } = buildAxes(sheet, zoom, layoutVersion)
    const showHeaders = sheet.props.showHeaders
    if (sheet.props.view === 'pageLayout') {
      const paged = pageGeometry(sheet, useDoc.getState().version, layoutVersion)
      const headerH = showHeaders ? Math.round(20 * zoom) : 0, headerW = showHeaders ? rowHeaderWidth(paged.pages.rows.lineAt(scroll.current.y + size.h), zoom) : 0
      return { geom: { ...paged, headerW, headerH, frozenRows: 0, frozenCols: 0 }, width: size.w, height: size.h, scrollX: scroll.current.x, scrollY: scroll.current.y }
    }
    const headerH = showHeaders && !place?.bottom ? Math.round(20 * zoom) : 0
    const approxLast = rows.indexAt((place ? lowestScroll(scroll.current.y) : scroll.current.y) + rows.offset(sheet.props.freeze?.rows ?? 0) + size.h)
    const headerW = showHeaders && !place?.right ? rowHeaderWidth(approxLast, zoom) : 0
    const fr = Math.min(sheet.props.freeze?.rows ?? 0, MAX_ROWS - 1)
    const fc = Math.min(sheet.props.freeze?.cols ?? 0, MAX_COLS - 1)
    return { geom: { rows, cols, zoom, headerW, headerH, frozenRows: fr, frozenCols: fc }, width: size.w, height: size.h, scrollX: scroll.current.x, scrollY: scroll.current.y }
  }, [sheet, layoutVersion, size.w, size.h, place?.right, place?.bottom, !place])

  const clampScroll = useCallback((vp: Viewport, x: number, y: number) => {
    const max = scrollLimit(vp)
    return { x: Math.max(0, Math.min(max.x, x)), y: Math.max(0, Math.min(max.y, y)) }
  }, [])

  // --------------------------------------------------------------------------
  // drawing
  // --------------------------------------------------------------------------

  const stateRef = useRef({ wb, sheet, selection, editing, clip, showFormulas, showGridlines })
  stateRef.current = { wb, sheet, selection, editing, clip, showFormulas, showGridlines }
  const cfRef = useRef<{ key: string; ev: CfEvaluator } | null>(null)
  const previewRef = useRef<{ fill: RangeAddress | null; move: RangeAddress | null; guide: { x?: number; y?: number; w?: number } | null }>({ fill: null, move: null, guide: null })

  // A frame can be waiting while React renders a newer layout: it must paint with the newest one,
  // or cells keep the old row positions under new headers.
  const drawRef = useRef<() => void>(() => {})
  const frame = useCallback(() => drawRef.current(), [])
  const draw = useCallback(() => {
    const p = pending.current
    p.raf = 0
    const vp = computeViewport()
    vpRef.current = vp
    const dpr = window.devicePixelRatio || 1
    const st = stateRef.current
    const host = hostFor(st.wb)
    if (host) {
      // DocumentHost: tell it which tiles are on screen (cheap when unchanged).
      const span = visibleSpan(vp)
      // Titles repeated on each page are on screen as frozen lines are.
      const p = vp.geom.pages, titles = (t: readonly [number, number] | null | undefined) => (t ? t[1] + 1 : 0)
      host.setViewport(st.sheet.id, span.rows.first, span.rows.last, span.cols.first, span.cols.last, vp.geom.frozenRows || titles(p?.rows.titles), vp.geom.frozenCols || titles(p?.cols.titles), id)
    }
    const theme = themeRef.current
    if (p.base && baseRef.current) {
      p.base = false
      const canvas = baseRef.current
      const ctx = canvas.getContext('2d')!
      ctx.setTransform(dpr, 0, 0, dpr, 0, 0)
      const cfKey = `${st.sheet.id}:${useDoc.getState().version}`
      if (!cfRef.current || cfRef.current.key !== cfKey) cfRef.current = { key: cfKey, ev: host ? tileCfEvaluator(host, st.sheet) : new CfEvaluator(st.wb, st.sheet) }
      const now = performance.now()
      drawGrid(ctx, {
        wb: st.wb,
        sheet: st.sheet,
        vp,
        theme,
        selection: st.selection,
        showFormulas: st.showFormulas,
        showGridlines: st.showGridlines,
        headers: false,
        editingCell: st.editing && st.editing.sheetId === st.sheet.id ? { row: st.editing.row, col: st.editing.col } : null,
        cf: cfRef.current.ev,
        pageBreaks: pageBreaksFor(st.sheet, useDoc.getState().version),
        preview: st.sheet.props.view ? pagePreviewOf(st.sheet, useDoc.getState().version) : null,
        now,
        filterButtons: sheetFilterButtons(st.sheet)
      })
    }
    if (p.flash && flashRef.current) {
      p.flash = false
      const ctx = flashRef.current.getContext('2d')!
      ctx.setTransform(dpr, 0, 0, dpr, 0, 0)
      const now = performance.now()
      pruneFlash(now)
      if (drawFlash(ctx, vp, st.sheet.id, theme.claude, now)) {
        p.flash = true
        if (!p.raf) p.raf = requestAnimationFrame(frame)
      }
    }
    const previous = lastViewport.current
    const moved = !previous || previous.sheet !== st.sheet || !sameViewport(previous.vp, vp)
    // Retain the newest axes even when a layout revision rebuilt equivalent geometry.
    // Otherwise every animation frame would repeat the deep equality check.
    if (previous) { previous.sheet = st.sheet; previous.vp = vp }
    else lastViewport.current = { sheet: st.sheet, vp }
    if (moved) notifyViewport()
    if (p.over && overRef.current) {
      p.over = false
      const ctx = overRef.current.getContext('2d')!
      ctx.setTransform(dpr, 0, 0, dpr, 0, 0)
      const e = st.editing
      const refs: { range: RangeAddress; color: string; dashed?: boolean }[] = []
      if (e && e.text.startsWith('=')) {
        for (const r of withStructured(coloredRefs(e.text), structuredRefs(st.wb, e.text, e))) {
          const onSheet = r.sheetId ? r.sheetId === st.sheet.id : r.token.sheet ? st.wb.getSheetByName(r.token.sheet)?.id === st.sheet.id : e.sheetId === st.sheet.id
          if (onSheet && r.token.range) refs.push({ range: r.token.range, color: r.color, dashed: !!e.point && r.token.start === e.point.start })
        }
      }
      const elsewhere = useViews.getState().pointing?.at
      if (elsewhere?.sheetId === st.sheet.id) refs.push({ range: elsewhere, color: theme.accent, dashed: true })
      const a = st.selection.active
      const activeRange = st.sheet.mergeAt(a.row, a.col) ?? { start: a, end: a }
      const spill = spillRange(st.sheet, a)
      drawOverlay(ctx, {
        vp,
        theme,
        selection: st.selection,
        showSelection: !(e && e.sheetId !== st.sheet.id),
        showFillHandle: !e,
        ants: st.clip && st.clip.sheetId === st.sheet.id ? { range: st.clip.range, ranges: st.clip.ranges, phase: antsPhase.current } : null,
        refs,
        fillPreview: previewRef.current.fill,
        movePreview: previewRef.current.move,
        spill,
        editing: !!e,
        activeRange
      })
      const audit = useAudit.getState()
      const marks = audit.marks.sheetId === st.sheet.id ? audit.marks.items : []
      if (marks.length || audit.arrows.length) drawAudit(ctx, vp, marks, layoutArrows(vp, st.sheet.id, audit.arrows), document.documentElement.dataset.theme === 'dark' ? DARK_COLORS : LIGHT_COLORS)
      // Headers depend on selection, cells do not. Share the cheap overlay layer rather than
      // allocating another full-DPR canvas or repainting text on every selection movement.
      drawHeaders(ctx, { vp, theme, selection: st.selection })
      const guide = previewRef.current.guide
      if (guide) {
        ctx.fillStyle = theme.accent
        const w = guide.w ?? 1, off = Math.floor(w / 2)
        if (guide.x !== undefined) ctx.fillRect(Math.round(guide.x) - off, 0, w, vp.height)
        if (guide.y !== undefined) ctx.fillRect(0, Math.round(guide.y) - off, vp.width, w)
      }
    }
  }, [computeViewport, frame])
  drawRef.current = draw

  const invalidate = useCallback((base = true) => {
    const p = pending.current
    if (base) p.base = true
    p.over = true
    p.flash = true
    if (!p.raf) p.raf = requestAnimationFrame(frame)
    // eslint-disable-next-line react-hooks/exhaustive-deps -- a new draw means a new layout: repaint
  }, [draw, frame])

  // Light/dark theme switch (File › Options › Office Theme): re-read the canvas colours and repaint.
  useEffect(() => {
    const host = hostRef.current
    if (!host) return
    const mo = new MutationObserver(() => { themeRef.current = readTheme(host); invalidate() })
    mo.observe(document.documentElement, { attributes: true, attributeFilter: ['data-theme'] })
    // The lines of page breaks in Normal view.
    const off = useUi.subscribe((s, prev) => { if (s.showPageBreaks !== prev.showPageBreaks) invalidate() })
    // Tracer arrows and error triangles.
    const offAudit = useAudit.subscribe((s, prev) => { if (s.arrows !== prev.arrows || s.marks !== prev.marks) invalidate(false) })
    return () => { mo.disconnect(); off(); offAudit() }
  }, [invalidate])

  // canvas sizing
  useLayoutEffect(() => {
    const host = hostRef.current
    if (!host) return
    themeRef.current = readTheme(host)
    const ro = new ResizeObserver(() => {
      const r = host.getBoundingClientRect()
      setSize({ w: Math.max(50, Math.floor(r.width)), h: Math.max(50, Math.floor(r.height)) })
    })
    ro.observe(host)
    return () => ro.disconnect()
  }, [])

  useLayoutEffect(() => {
    const dpr = window.devicePixelRatio || 1
    for (const c of [baseRef.current, flashRef.current, overRef.current]) {
      if (!c) continue
      c.width = Math.round(size.w * dpr)
      c.height = Math.round(size.h * dpr)
      c.style.width = `${size.w}px`
      c.style.height = `${size.h}px`
    }
    invalidate()
  }, [size, invalidate])

  // DPR changes (moving between monitors)
  useEffect(() => {
    return watchDpr(() => setSize(s => ({ ...s })))
  }, [])

  // The first row and column shown stay where they are when those before them change their size.
  const axesRef = useRef<{ sheetId: string; geom: Viewport['geom'] } | null>(null)
  useLayoutEffect(() => {
    const was = axesRef.current, { geom } = computeViewport()
    axesRef.current = { sheetId: sheet.id, geom }
    if (!was || was.sheetId !== sheet.id) return
    const at = scroll.current, next = { x: keepScrolled(was.geom, geom, 'cols', at.x), y: keepScrolled(was.geom, geom, 'rows', at.y) }
    if (next.x === at.x && next.y === at.y) return
    scroll.current = next
    setScrollState(next)
  }, [sheet, layoutVersion, computeViewport, sheet.props.zoom, sheet.props.view, sheet.props.print])

  // restore per-sheet scroll on sheet switch
  useEffect(() => {
    const of = placeRef.current, now = stateRef.current.sheet
    scroll.current = savedScroll(now, of, linesOf(now))
    setScrollState({ ...scroll.current })
    invalidate()
    // Leaving a split (or splitting) puts the positions itself; what was scrolled here must not come after.
    return () => { const left = useDoc.getState().workbook.getSheet(sheetId); if (sameShape(left && shownSplit(left.props), of?.split)) keepScroll(sheetId, of, scroll.current) }
  }, [sheetId, invalidate])
  useEffect(() => place && joinPanes({
    place, y: () => scroll.current.y,
    follow: (x, y) => {
      const next = { x: x ?? scroll.current.x, y: y ?? scroll.current.y }
      if (next.x !== scroll.current.x || next.y !== scroll.current.y) { scroll.current = next; setScrollState(next) }
      invalidate()
    }
  }), [place, invalidate])

  useEffect(() => invalidate(false), [pointing, invalidate])
  useEffect(() => invalidate(), [version, layoutVersion, editing, showFormulas, showGridlines, sheet, invalidate])
  useEffect(() => invalidate(false), [selection, invalidate])
  useEffect(() => invalidate(false), [clip, invalidate])
  useEffect(() => onFlash(() => {
    const p = pending.current
    p.flash = true
    if (!p.raf) p.raf = requestAnimationFrame(frame)
  }), [frame])

  // marching ants animation
  useEffect(() => {
    if (!clip) return
    const t = window.setInterval(() => {
      antsPhase.current = (antsPhase.current + 1) % 8
      invalidate(false)
    }, 90)
    return () => window.clearInterval(t)
  }, [clip, invalidate])

  // --------------------------------------------------------------------------
  // scrolling & reveal
  // --------------------------------------------------------------------------

  const setScroll = useCallback((x: number, y: number) => {
    const vp = vpRef.current ?? computeViewport()
    const c = clampScroll(vp, x, y)
    if (c.x === scroll.current.x && c.y === scroll.current.y) return
    const was = scroll.current
    scroll.current = c
    setScrollState(c)
    invalidate()
    if (placeRef.current) scrolled(placeRef.current, c.x !== was.x ? c.x : undefined, c.y !== was.y ? c.y : undefined)
    tellScroll(placeRef.current?.id ?? 'tl', vp, was, c)
  }, [clampScroll, computeViewport, invalidate])

  const reveal = useCallback((addr: CellAddress) => {
    const vp = computeViewport()
    const m = sheet.mergeAt(addr.row, addr.col)
    const target = m ? m.start : addr
    const s = scrollToReveal(vp, target.row, target.col)
    setScroll(s.scrollX, s.scrollY)
  }, [computeViewport, setScroll, sheet])

  const focus = useCallback(() => {
    if (!focusEditor()) sinkRef.current?.focus({ preventScroll: true })
  }, [])

  useLayoutEffect(() => {
    const ctl: GridController = {
      focus,
      reveal,
      viewport: () => vpRef.current ?? computeViewport(),
      clientRect: (range) => {
        const host = hostRef.current
        const vp = vpRef.current
        if (!host || !vp) return null
        const b = host.getBoundingClientRect()
        const r = visibleRangeBounds(vp, range)
        if (!r) return null
        return { x: r.x + b.left, y: r.y + b.top, w: r.w, h: r.h }
      },
      redraw: () => invalidate(),
      scrollTo: setScroll
    }
    ownCtl.current = ctl
    paneCtls.set(id, ctl)
    if (active) gridCtl.current = ctl
    return () => {
      if (gridCtl.current === ctl) gridCtl.current = null
      if (paneCtls.get(id) === ctl) paneCtls.delete(id)
    }
  }, [focus, reveal, computeViewport, invalidate, setScroll, id, active])
  useEffect(() => () => hostFor(stateRef.current.wb)?.dropPane(id), [id])
  const paneContext = useMemo(() => ({ ctl: ownCtl, active }), [active])

  useEffect(() => {
    if (!editing && active) focus()
  }, [editing, focus, sheetId, active])

  // wheel
  useEffect(() => {
    const el = overRef.current
    if (!el) return
    const onWheel = (e: WheelEvent) => {
      e.preventDefault()
      if (e.ctrlKey || e.metaKey) {
        const z = sheet.props.zoom || 1
        const next = Math.max(0.1, Math.min(4, Math.round((z * (e.deltaY < 0 ? 1.1 : 1 / 1.1)) * 100) / 100))
        cmd.setSheetView(wb, sheet.id, { zoom: next })
        return
      }
      const vp = vpRef.current ?? computeViewport()
      const unit = e.deltaMode === 1 ? vp.geom.rows.defaultSize : e.deltaMode === 2 ? vp.height : 1
      let dx = e.deltaX * unit
      let dy = e.deltaY * unit
      if (e.shiftKey && !dx) {
        dx = dy
        dy = 0
      }
      setScroll(scroll.current.x + dx, scroll.current.y + dy)
    }
    el.addEventListener('wheel', onWheel, { passive: false })
    return () => el.removeEventListener('wheel', onWheel)
  }, [computeViewport, setScroll, sheet, wb])

  // --------------------------------------------------------------------------
  // pointer interaction
  // --------------------------------------------------------------------------

  const localPoint = (e: { clientX: number; clientY: number }) => {
    const b = overRef.current!.getBoundingClientRect()
    return { x: e.clientX - b.left, y: e.clientY - b.top }
  }

  const doc = () => useDoc.getState()

  /** Page Break Preview: a break or an edge of the print area under the pointer. */
  const pageHit = (vp: Viewport, x: number, y: number) => (sheet.props.view === 'pageBreakPreview' && !useUi.getState().editing ? previewHit(vp, pagePreviewOf(sheet, doc().version), x, y) : null)

  const topVisibleRow = () => {
    const vp = vpRef.current ?? computeViewport()
    return vp.geom.frozenRows > 0 ? 0 : visibleSpan(vp).rows.first
  }
  const leftVisibleCol = () => {
    const vp = vpRef.current ?? computeViewport()
    return vp.geom.frozenCols > 0 ? 0 : visibleSpan(vp).cols.first
  }

  const applyDrag = useCallback((x: number, y: number, ctrl: boolean) => {
    const d = drag.current
    const vp = vpRef.current
    if (!d || !vp) return
    const hit = hitTest(vp, x, y)
    const merges = sheet.props.merges
    switch (d.kind) {
      case 'select': {
        const r = expandForMerges(merges, normalizeRange(d.anchor, { row: hit.row, col: hit.col }))
        doc().setSelection({ active: d.anchor, ranges: [...d.base, r] })
        break
      }
      case 'cols': {
        const r = { start: { row: 0, col: Math.min(d.anchor, hit.col) }, end: { row: MAX_ROWS - 1, col: Math.max(d.anchor, hit.col) } }
        doc().setSelection({ active: { row: topVisibleRow(), col: d.anchor }, ranges: [...d.base, r] })
        break
      }
      case 'rows': {
        const r = { start: { row: Math.min(d.anchor, hit.row), col: 0 }, end: { row: Math.max(d.anchor, hit.row), col: MAX_COLS - 1 } }
        doc().setSelection({ active: { row: d.anchor, col: leftVisibleCol() }, ranges: [...d.base, r] })
        break
      }
      case 'resizeCol': {
        const left = cellRect(vp, 0, d.col).x
        const size = Math.max(0, Math.round((x - left) / vp.geom.zoom))
        d.size = size
        previewRef.current.guide = { x: left + size * vp.geom.zoom }
        resizeTip.current?.({ x: x + 12, y: 4, text: `Width: ${(size / 7.6).toFixed(2)} (${size} pixels)` })
        invalidate(false)
        break
      }
      case 'resizeRow': {
        const top = cellRect(vp, d.row, 0).y
        const size = Math.max(0, Math.round((y - top) / vp.geom.zoom))
        d.size = size
        previewRef.current.guide = { y: top + size * vp.geom.zoom }
        resizeTip.current?.({ x: 4, y: y + 12, text: `Height: ${(size * 0.75).toFixed(2)} (${size} pixels)` })
        invalidate(false)
        break
      }
      case 'fill': {
        const S = d.source
        const P = { row: hit.row, col: hit.col }
        const dv = P.row > S.end.row ? P.row - S.end.row : P.row < S.start.row ? S.start.row - P.row : 0
        const dh = P.col > S.end.col ? P.col - S.end.col : P.col < S.start.col ? S.start.col - P.col : 0
        let t: RangeAddress
        if (dv === 0 && dh === 0) t = { start: S.start, end: { row: Math.max(S.start.row, Math.min(S.end.row, P.row)), col: S.end.col } }
        else if (dv >= dh) t = P.row > S.end.row ? { start: S.start, end: { row: P.row, col: S.end.col } } : { start: { row: P.row, col: S.start.col }, end: S.end }
        else t = P.col > S.end.col ? { start: S.start, end: { row: S.end.row, col: P.col } } : { start: { row: S.start.row, col: P.col }, end: S.end }
        d.target = t
        previewRef.current.fill = t
        invalidate(false)
        break
      }
      case 'move': {
        const dr = hit.row - d.grab.row
        const dc = hit.col - d.grab.col
        const rows = d.source.end.row - d.source.start.row
        const cols = d.source.end.col - d.source.start.col
        const sr = Math.max(0, Math.min(MAX_ROWS - 1 - rows, d.source.start.row + dr))
        const sc = Math.max(0, Math.min(MAX_COLS - 1 - cols, d.source.start.col + dc))
        d.target = { start: { row: sr, col: sc }, end: { row: sr + rows, col: sc + cols } }
        d.copy = ctrl
        previewRef.current.move = d.target
        invalidate(false)
        break
      }
      case 'point':
        pointAt({ row: hit.row, col: hit.col }, true, sheet.id, d.anchor)
        break
      case 'pointElsewhere':
        if (hit.row === d.at.row && hit.col === d.at.col) break
        d.at = { row: hit.row, col: hit.col }
        pointElsewhere(sheet.id, d.at, true)
        break
      case 'page': {
        const preview = pagePreviewOf(sheet, doc().version), h = d.hit
        if (h.kind === 'break') {
          d.to = lineAt(vp, h.axis, h.axis === 'row' ? y : x)
          previewRef.current.guide = { [h.axis === 'row' ? 'y' : 'x']: linePx(vp, h.axis, d.to), w: 3 }
        } else {
          d.area = draggedArea(vp, preview.layout.areas[h.area] ?? d.area, h.sides, x, y)
          const { top, bottom, left, right } = h.sides
          previewRef.current.guide = { ...(top || bottom ? { y: linePx(vp, 'row', top ? d.area.start.row : d.area.end.row + 1) } : {}), ...(left || right ? { x: linePx(vp, 'col', left ? d.area.start.col : d.area.end.col + 1) } : {}), w: 3 }
        }
        invalidate(false)
        break
      }
    }
  }, [sheet, invalidate])

  const stopAutoScroll = () => {
    if (autoScrollTimer.current) window.clearInterval(autoScrollTimer.current)
    autoScrollTimer.current = null
  }

  const autoScroll = useCallback(() => {
    const lp = lastPointer.current
    const vp = vpRef.current
    if (!lp || !vp || !drag.current) return
    const g = vp.geom
    const f = frozenSize(g)
    let dx = 0
    let dy = 0
    const k = drag.current.kind
    const horiz = k !== 'rows' && k !== 'resizeRow' && k !== 'resizeCol'
    const vert = k !== 'cols' && k !== 'resizeCol' && k !== 'resizeRow'
    if (horiz) {
      if (lp.x > vp.width - 4) dx = Math.min(200, (lp.x - vp.width + 4) * 1.5)
      else if (lp.x < g.headerW + f.w && scroll.current.x > 0) dx = -Math.min(200, (g.headerW + f.w - lp.x + 4) * 1.5)
    }
    if (vert) {
      if (lp.y > vp.height - 4) dy = Math.min(300, (lp.y - vp.height + 4) * 1.5)
      else if (lp.y < g.headerH + f.h && scroll.current.y > 0) dy = -Math.min(300, (g.headerH + f.h - lp.y + 4) * 1.5)
    }
    if (dx || dy) {
      setScroll(scroll.current.x + dx, scroll.current.y + dy)
      vpRef.current = computeViewport()
      applyDrag(lp.x, lp.y, lp.ctrl)
    }
  }, [applyDrag, computeViewport, setScroll])

  const onPointerDown = useCallback(async (e: React.PointerEvent) => {
    if (e.button !== 0 && e.button !== 2) return
    const serial = ++pointerSerial.current
    const vp = vpRef.current ?? computeViewport()
    const { x, y } = localPoint(e)
    const hit = hitTest(vp, x, y)
    const ctrl = modKey(e)
    const st = doc()
    const sel = st.selection
    const ui = useUi.getState()
    ui.set({ menu: null, filterMenu: null })
    if (e.button === 2) {
      // right click: select under pointer when outside current selection
      const inside = sel.ranges.some((r) => hit.zone === 'colHeader'
        ? isWholeCols(r) && hit.col >= r.start.col && hit.col <= r.end.col
        : hit.zone === 'rowHeader'
          ? isWholeRows(r) && hit.row >= r.start.row && hit.row <= r.end.row
          : hit.row >= r.start.row && hit.row <= r.end.row && hit.col >= r.start.col && hit.col <= r.end.col)
      if (!inside && !ui.editing) {
        if (hit.zone === 'colHeader') st.setSelection({ active: { row: topVisibleRow(), col: hit.col }, ranges: [{ start: { row: 0, col: hit.col }, end: { row: MAX_ROWS - 1, col: hit.col } }] })
        else if (hit.zone === 'rowHeader') st.setSelection({ active: { row: hit.row, col: leftVisibleCol() }, ranges: [{ start: { row: hit.row, col: 0 }, end: { row: hit.row, col: MAX_COLS - 1 } }] })
        else if (hit.zone === 'cell') selectCell({ row: hit.row, col: hit.col }, false)
      }
      return
    }
    overRef.current?.setPointerCapture(e.pointerId)
    lastPointer.current = { x, y, ctrl, shift: e.shiftKey }

    // editing: point mode or commit
    if (ui.editing) {
      if (hit.zone === 'cell' && canPoint()) {
        e.preventDefault()
        const ed = ui.editing
        const anchor = e.shiftKey && ed.point ? ed.point.anchor : { row: hit.row, col: hit.col }
        pointAt({ row: hit.row, col: hit.col }, e.shiftKey, sheet.id, e.shiftKey ? anchor : undefined)
        drag.current = { kind: 'point', anchor }
        return
      }
      if (hit.zone === 'cell' && ui.editing.sheetId === sheet.id && ui.editing.row === hit.row && ui.editing.col === hit.col) return
      const ok = await commitEdit(null)
      if (!ok || serial !== pointerSerial.current) return
      if (placeRef.current) activatePane(sheet.id, placeRef.current.id)
    } else if (hit.zone === 'cell' && useViews.getState().pointing) {
      e.preventDefault()
      const at = { row: hit.row, col: hit.col }
      drag.current = { kind: 'pointElsewhere', at }
      pointElsewhere(sheet.id, at, e.shiftKey)
      return
    }

    // A margin or the space between pages.
    if (hit.zone === 'outside') return
    if (hit.zone === 'corner') {
      st.setSelection({ active: sel.active, ranges: [{ start: { row: 0, col: 0 }, end: { row: MAX_ROWS - 1, col: MAX_COLS - 1 } }] })
      return
    }
    if (hit.zone === 'colHeader') {
      if (hit.resizeCol >= 0) {
        drag.current = { kind: 'resizeCol', col: hit.resizeCol, startX: x, startSize: sheet.colWidth(hit.resizeCol), size: sheet.colWidth(hit.resizeCol) }
        return
      }
      const base = ctrl ? sel.ranges : []
      const anchor = e.shiftKey ? sel.active.col : hit.col
      drag.current = { kind: 'cols', anchor, additive: ctrl, base }
      applyDrag(x, y, ctrl)
      return
    }
    if (hit.zone === 'rowHeader') {
      if (hit.resizeRow >= 0) {
        drag.current = { kind: 'resizeRow', row: hit.resizeRow, startY: y, startSize: sheet.rowHeight(hit.resizeRow), size: sheet.rowHeight(hit.resizeRow) }
        return
      }
      const base = ctrl ? sel.ranges : []
      const anchor = e.shiftKey ? sel.active.row : hit.row
      drag.current = { kind: 'rows', anchor, additive: ctrl, base }
      applyDrag(x, y, ctrl)
      return
    }
    const page = pageHit(vp, x, y)
    if (page) {
      e.preventDefault()
      drag.current = { kind: 'page', hit: page, area: pagePreviewOf(sheet, doc().version).layout.areas[page.area], to: page.kind === 'break' ? page.from : 0 }
      return
    }
    // PivotTable buttons
    if (pivotPointerDown(sheet, vp, hit.row, hit.col, x, y, overRef.current!.getBoundingClientRect())) {
      e.preventDefault()
      drag.current = null
      return
    }
    // filter dropdown button
    const buttons = filterButtonsAt(sheet, hit.row, hit.col)
    if (buttons) {
      const br = filterButtonRect(cellRect(vp, hit.row, hit.col), vp.geom.zoom)
      if (x >= br.x && x <= br.x + br.w && y >= br.y && y <= br.y + br.h) {
        // The menu mounts during pointerdown. Suppress the compatibility
        // mousedown: otherwise its outside-click listener immediately closes
        // the new menu, and the grid steals focus from its search field.
        e.preventDefault()
        const b = overRef.current!.getBoundingClientRect()
        useUi.getState().set({ filterMenu: { sheetId: sheet.id, tableId: buttons.tableId, col: hit.col, x: b.left + br.x, y: b.top + br.y + br.h + 2 } })
        drag.current = null
        return
      }
    }
    // fill handle
    const fh = fillHandleRect(vp, sel)
    if (fh && x >= fh.x - 3 && x <= fh.x + fh.w + 3 && y >= fh.y - 3 && y <= fh.y + fh.h + 3) {
      drag.current = { kind: 'fill', source: sel.ranges[0], target: sel.ranges[0] }
      return
    }
    // drag selection border to move
    if (sel.ranges.length === 1 && onSelectionBorder(vp, sel.ranges[0], x, y)) {
      drag.current = { kind: 'move', source: sel.ranges[0], grab: { row: hit.row, col: hit.col }, target: sel.ranges[0], copy: ctrl }
      return
    }
    // hyperlink: ctrl/cmd-click follows
    const link = sheet.hyperlinks.get(hit.row * MAX_COLS + hit.col)
    if (link && ctrl) {
      followHyperlink(link.target)
      return
    }
    const target = { row: hit.row, col: hit.col }
    if (e.shiftKey) {
      const r = expandForMerges(sheet.props.merges, normalizeRange(sel.active, target))
      st.setSelection({ active: sel.active, ranges: [...sel.ranges.slice(0, -1), r] })
      drag.current = { kind: 'select', anchor: sel.active, additive: false, base: sel.ranges.slice(0, -1) }
      return
    }
    const m = sheet.mergeAt(target.row, target.col)
    const anchor = m ? m.start : target
    const base = ctrl ? sel.ranges : []
    // A click on a checkbox turns it, and selects its cell.
    if (!ctrl && onCheckbox(doc().workbook, sheet, vp, target.row, target.col, x, y)) window.addEventListener('pointerup', (u) => {
      const at = localPoint(u), now = vpRef.current
      if (now && !useUi.getState().painter && onCheckbox(doc().workbook, sheet, now, target.row, target.col, at.x, at.y)) cmd.toggleCheckboxes(doc().workbook, sheet.id, [{ start: anchor, end: anchor }])
    }, { once: true })
    drag.current = { kind: 'select', anchor, additive: ctrl, base }
    st.setSelection({ active: anchor, ranges: [...base, m ?? { start: target, end: target }] })
  }, [computeViewport, sheet, applyDrag])

  const onPointerMove = useCallback((e: React.PointerEvent) => {
    const { x, y } = localPoint(e)
    const ctrl = modKey(e)
    lastPointer.current = { x, y, ctrl, shift: e.shiftKey }
    const vp = vpRef.current
    if (!vp) return
    if (drag.current) {
      applyDrag(x, y, ctrl)
      if (!autoScrollTimer.current) autoScrollTimer.current = window.setInterval(autoScroll, 40)
      return
    }
    // hover cursor
    const hit = hitTest(vp, x, y)
    let c = 'cell'
    if (hit.zone === 'colHeader') c = hit.resizeCol >= 0 ? 'col-resize' : 's-resize'
    else if (hit.zone === 'rowHeader') c = hit.resizeRow >= 0 ? 'row-resize' : 'e-resize'
    else if (hit.zone === 'corner' || hit.zone === 'outside') c = 'default'
    else {
      const sel = doc().selection
      const fh = fillHandleRect(vp, sel), page = pageHit(vp, x, y)
      if (page) c = previewCursor(page)
      else if (!useUi.getState().editing && fh && x >= fh.x - 3 && x <= fh.x + fh.w + 3 && y >= fh.y - 3 && y <= fh.y + fh.h + 3) c = 'crosshair'
      else if (!useUi.getState().editing && sel.ranges.length === 1 && onSelectionBorder(vp, sel.ranges[0], x, y)) c = 'move'
      else if (ctrl && sheet.hyperlinks.has(hit.row * MAX_COLS + hit.col)) c = 'pointer'
      else if (useAudit.getState().arrows.length && arrowAt(layoutArrows(vp, sheet.id, useAudit.getState().arrows), x, y)) c = 'pointer'
      else {
        if (filterButtonsAt(sheet, hit.row, hit.col)) {
          const br = filterButtonRect(cellRect(vp, hit.row, hit.col), vp.geom.zoom)
          if (x >= br.x && x <= br.x + br.w && y >= br.y && y <= br.y + br.h) c = 'pointer'
        } else if (pivotHit(sheet, vp, hit.row, hit.col, x, y) || onCheckbox(doc().workbook, sheet, vp, hit.row, hit.col, x, y)) c = 'pointer'
      }
    }
    if (painter && c === 'cell') c = 'copy'
    if (c !== cursor) setCursor(c)
    hoverRef.current = hit
    scheduleHover(e.clientX, e.clientY, hit)
  }, [applyDrag, autoScroll, cursor, painter, sheet])

  const onPointerUp = useCallback((e: React.PointerEvent) => {
    pointerSerial.current++
    stopAutoScroll()
    const d = drag.current
    drag.current = null
    previewRef.current = { fill: null, move: null, guide: null }
    resizeTip.current?.(null)
    try {
      overRef.current?.releasePointerCapture(e.pointerId)
    } catch {
      /* ignore */
    }
    if (!d) return
    const st = doc()
    switch (d.kind) {
      case 'resizeCol': {
        const sel = st.selection
        const full = sel.ranges.filter(isWholeCols).find((r) => d.col >= r.start.col && d.col <= r.end.col)
        if (d.size === d.startSize) break
        wb.transact('Column width', () => {
          if (full) sel.ranges.filter(isWholeCols).forEach((r) => cmd.setColWidths(wb, sheet.id, r.start.col, r.end.col, d.size))
          else cmd.setColWidths(wb, sheet.id, d.col, d.col, d.size)
          if (d.size > 0 && sheet.hiddenCols.has(d.col)) cmd.setHidden(wb, sheet.id, 'col', d.col, d.col, false)
        })
        break
      }
      case 'resizeRow': {
        const sel = st.selection
        const full = sel.ranges.filter(isWholeRows).find((r) => d.row >= r.start.row && d.row <= r.end.row)
        if (d.size === d.startSize) break
        wb.transact('Row height', () => {
          if (full) sel.ranges.filter(isWholeRows).forEach((r) => cmd.setRowHeights(wb, sheet.id, r.start.row, r.end.row, d.size))
          else cmd.setRowHeights(wb, sheet.id, d.row, d.row, d.size)
          if (d.size > 0 && sheet.hiddenRows.has(d.row)) cmd.setHidden(wb, sheet.id, 'row', d.row, d.row, false)
        })
        break
      }
      case 'fill': {
        const same = d.target.start.row === d.source.start.row && d.target.start.col === d.source.start.col && d.target.end.row === d.source.end.row && d.target.end.col === d.source.end.col
        if (same) break
        const ctrl = modKey(e)
        const single = d.source.start.row === d.source.end.row && d.source.start.col === d.source.end.col
        const numeric = single && typeof sheet.getValue(d.source.start.row, d.source.start.col) === 'number'
        const mode = ctrl ? (numeric ? 'series' : 'copy') : 'auto'
        autoFill(wb, sheet.id, d.source, d.target, { mode })
        growTables(sheet.id, [d.target])
        const grown = d.target.end.row >= d.source.end.row && d.target.end.col >= d.source.end.col && d.target.start.row <= d.source.start.row && d.target.start.col <= d.source.start.col
        const finalSel = grown ? d.target : { start: d.source.start, end: d.target.end }
        st.setSelection({ active: st.selection.active, ranges: [finalSel] })
        useUi.getState().set({ lastFill: { sheetId: sheet.id, source: d.source, target: d.target } })
        break
      }
      case 'move': {
        const same = d.target.start.row === d.source.start.row && d.target.start.col === d.source.start.col
        if (same || (!d.copy && dropPivotItem(sheet, d.source, d.target))) break
        void (async () => {
          let occupied = false
          if (hostFor(wb)) {
            // DocumentHost: count the target's filled cells there, minus the overlap with the source.
            const overlap = { start: { row: Math.max(d.source.start.row, d.target.start.row), col: Math.max(d.source.start.col, d.target.start.col) }, end: { row: Math.min(d.source.end.row, d.target.end.row), col: Math.min(d.source.end.col, d.target.end.col) } }
            const hasOverlap = overlap.start.row <= overlap.end.row && overlap.start.col <= overlap.end.col
            const [inTarget, inOverlap] = await Promise.all([docQuery<number>('countFilled', d.target), hasOverlap ? docQuery<number>('countFilled', overlap) : 0])
            occupied = inTarget - inOverlap > 0
          } else for (const [a] of sheet.cellsInRange(d.target)) {
            const inSrc = a.row >= d.source.start.row && a.row <= d.source.end.row && a.col >= d.source.start.col && a.col <= d.source.end.col
            const c = sheet.cells.peek(a.row * MAX_COLS + a.col)
            if (!inSrc && c && (c.value !== null || c.formula !== undefined)) occupied = true
          }
          if (occupied) {
            const b = await useUi.getState().showMessage('Mythra Ledger', "There's already data here. Do you want to replace it?", ['OK', 'Cancel'])
            if (b !== 'OK') return
          }
          if (d.copy) await docOp('copyRange', { source: d.source, target: d.target })
          else cmd.moveRange(wb, sheet.id, d.source, sheet.id, d.target.start)
          const off = { row: st.selection.active.row - d.source.start.row, col: st.selection.active.col - d.source.start.col }
          st.setSelection({ active: { row: d.target.start.row + off.row, col: d.target.start.col + off.col }, ranges: [d.target] })
        })()
        break
      }
      case 'pointElsewhere':
        pointElsewhere(sheet.id, d.at, true, true)
        break
      case 'page': {
        const h = d.hit, was = pagePreviewOf(sheet, st.version).layout.areas[h.area]
        if (h.kind === 'break') { if (d.to !== h.from) printCmd.movePageBreak(wb, sheet.id, { axis: h.axis, area: h.area, from: h.from, to: d.to }) }
        else if (JSON.stringify(d.area) !== JSON.stringify(was)) printCmd.resizePrintArea(wb, sheet.id, h.area, d.area)
        break
      }
      case 'select':
      case 'cols':
      case 'rows':
        if (useUi.getState().painter) applyPainter()
        break
    }
    // Content mutations above emit their own document invalidation; ending a plain selection
    // or cancelled preview must not repaint all cell text.
    invalidate(false)
  }, [wb, sheet, invalidate])

  const onDoubleClick = useCallback((e: React.MouseEvent) => {
    const vp = vpRef.current
    if (!vp) return
    const { x, y } = localPoint(e)
    const hit = hitTest(vp, x, y)
    const st = doc()
    if (hit.zone === 'colHeader' && hit.resizeCol >= 0) {
      const sel = st.selection
      const full = sel.ranges.filter(isWholeCols).find((r) => hit.resizeCol >= r.start.col && hit.resizeCol <= r.end.col)
      wb.transact('AutoFit column', () => {
        if (full) sel.ranges.filter(isWholeCols).forEach((r) => autofitColumns(r.start.col, r.end.col))
        else autofitColumns(hit.resizeCol, hit.resizeCol)
      })
      return
    }
    if (hit.zone === 'rowHeader' && hit.resizeRow >= 0) {
      autofitRows([{ from: hit.resizeRow, to: hit.resizeRow }])
      return
    }
    if (hit.zone !== 'cell') return
    const arrow = arrowAt(layoutArrows(vp, sheet.id, useAudit.getState().arrows), x, y)
    if (arrow) return followArrow(arrow, x, y, sheet.id, e.clientX, e.clientY)
    const sel = st.selection
    const fh = fillHandleRect(vp, sel)
    if (fh && x >= fh.x - 3 && x <= fh.x + fh.w + 3 && y >= fh.y - 3 && y <= fh.y + fh.h + 3) {
      // fill down to the length of the adjacent data
      const S = sel.ranges[0]
      // The adjacent data may run far past the cached tiles: the extent comes from the document.
      void after(docQuery<number>('fillExtent', S), (end) => {
        if (end > S.end.row) {
          autoFill(wb, sheet.id, S, { start: S.start, end: { row: end, col: S.end.col } })
          growTables(sheet.id, [{ start: S.start, end: { row: end, col: S.end.col } }])
          st.setSelection({ active: sel.active, ranges: [{ start: S.start, end: { row: end, col: S.end.col } }] })
        }
      })
      return
    }
    if (useUi.getState().editing) return
    if (pivotDoubleClick(sheet, hit.row, hit.col)) return
    // text editing: position caret near the click (end of text)
    beginEdit({ mode: 'edit' })
  }, [wb, sheet])

  const onContextMenu = useCallback((e: React.MouseEvent) => {
    e.preventDefault()
    const vp = vpRef.current
    if (!vp) return
    const { x, y } = localPoint(e)
    const hit = hitTest(vp, x, y)
    if (useUi.getState().editing || hit.zone === 'outside') return
    const items = hit.zone === 'colHeader' ? colHeaderMenu() : hit.zone === 'rowHeader' ? rowHeaderMenu() : cellMenu()
    openMenu(e.clientX, e.clientY, items)
  }, [])

  // context menu via keyboard
  useEffect(() => {
    if (!active) return
    const h = () => {
      const r = gridCtl.current?.clientRect({ start: doc().selection.active, end: doc().selection.active })
      if (r) openMenu(r.x + r.w / 2, r.y + r.h / 2, cellMenu())
    }
    window.addEventListener('cellar:contextMenuAtSelection', h)
    return () => window.removeEventListener('cellar:contextMenuAtSelection', h)
  }, [active])

  // hover tooltips (comments, links)
  const hoverRef = useRef<Hit | null>(null)
  const hoverTimer = useRef<number | null>(null)
  const [hoverTip, setHoverTip] = useState<{ x: number; y: number; text: string } | null>(null)
  const cancelDrag = () => {
    pointerSerial.current++
    stopAutoScroll()
    if (drag.current?.kind === 'pointElsewhere') pointElsewhere(sheet.id, drag.current.at, true, true)
    drag.current = null
    lastPointer.current = null
    previewRef.current = { fill: null, move: null, guide: null }
    resizeTip.current?.(null)
    invalidate(false)
  }
  useEffect(() => {
    setHoverTip(null)
    return () => { if (hoverTimer.current) clearTimeout(hoverTimer.current) }
  }, [sheetId, wb])
  useEffect(() => () => {
    // Reset the handle too: React StrictMode (dev) unmounts and remounts every effect once, and a
    // stale nonzero handle would make every later `if (!p.raf)` skip scheduling, so the grid would
    // never paint.
    if (pending.current.raf) cancelAnimationFrame(pending.current.raf)
    pending.current.raf = 0
    if (autoScrollTimer.current) clearInterval(autoScrollTimer.current)
    if (hoverTimer.current) clearTimeout(hoverTimer.current)
    drag.current = null
    pointerSerial.current++
  }, [])
  const scheduleHover = (clientX: number, clientY: number, hit: Hit) => {
    if (hoverTimer.current) window.clearTimeout(hoverTimer.current)
    if (hit.zone !== 'cell') {
      setHoverTip(null)
      leaveCard()
      return
    }
    const m = sheet.mergeAt(hit.row, hit.col), at = m?.start ?? hit
    const key = at.row * MAX_COLS + at.col
    const comment = sheet.comments.get(key)
    const link = sheet.hyperlinks.get(key)
    if (!comment) leaveCard()
    if (!comment && !link) {
      setHoverTip(null)
      return
    }
    hoverTimer.current = window.setTimeout(() => {
      if (comment) hoverCard({ sheetId: sheet.id, row: at.row, col: at.col })
      else if (link) setHoverTip({ x: clientX + 12, y: clientY + 16, text: `${link.tooltip ? link.tooltip + '\n' : ''}${link.target}\n${navigator.platform.includes('Mac') ? '⌘' : 'Ctrl'}+click to follow link` })
    }, 350)
  }

  // --------------------------------------------------------------------------
  // keyboard / clipboard on the focus sink
  // --------------------------------------------------------------------------

  const onKeyDown = (e: React.KeyboardEvent) => {
    if (useUi.getState().editing) return
    if (e.key === 'F6' && !e.ctrlKey) {
      e.preventDefault()
      if (nextPane(e.shiftKey)) return
      document.querySelector<HTMLElement>(e.shiftKey ? '.fx-bar-input' : '.ribbon-tab.active')?.focus()
      return
    }
    gridKeyDown(e.nativeEvent)
  }

  const onCompositionEnd = (e: React.CompositionEvent<HTMLTextAreaElement>) => {
    const text = e.data
    if (sinkRef.current) sinkRef.current.value = ''
    if (text && !useUi.getState().editing) beginEdit({ text, mode: 'enter' })
  }

  const onInput = (e: React.FormEvent<HTMLTextAreaElement>) => {
    const ta = e.currentTarget
    if ((e.nativeEvent as InputEvent).isComposing) return
    const text = ta.value
    ta.value = ''
    if (text && !useUi.getState().editing) beginEdit({ text, mode: 'enter' })
  }

  useEffect(() => {
    const sink = sinkRef.current
    if (!sink) return
    const onCopy = (e: ClipboardEvent) => void copySelection(false, e)
    const onCut = (e: ClipboardEvent) => void copySelection(true, e)
    const onPaste = (e: ClipboardEvent) => void pasteClipboard({}, e)
    sink.addEventListener('copy', onCopy)
    sink.addEventListener('cut', onCut)
    sink.addEventListener('paste', onPaste)
    return () => {
      sink.removeEventListener('copy', onCopy)
      sink.removeEventListener('cut', onCut)
      sink.removeEventListener('paste', onPaste)
    }
  }, [])

  // --------------------------------------------------------------------------
  // render
  // --------------------------------------------------------------------------

  const vp = vpRef.current ?? computeViewport()
  const used = usedMemo
  const ext = scrollExtent({ ...vp, scrollX: scrollState.x, scrollY: scrollState.y }, used ? used.end : null)
  const f = frozenSize(vp.geom)
  const paneW = Math.max(1, size.w - vp.geom.headerW - f.w)
  const paneH = Math.max(1, size.h - vp.geom.headerH - f.h)
  void forceRender

  const take = () => { forgetVisited(); activatePane(sheet.id, id) }
  const splittable = !sheet.props.freeze && sheet.props.view !== 'pageLayout' && !sheet.props.chartSheet
  return (
    <PaneContext value={paneContext}>
    <div className="grid-wrap" data-pane={place && id} onPointerDownCapture={place && (() => { if (!useUi.getState().editing) take() })}>
      {!place?.bottom && <OutlineGutter axis="col" sheet={sheet} vp={vp} />}
      {!place?.right && <OutlineGutter axis="row" sheet={sheet} vp={vp} />}
      <div className="grid-host" ref={hostRef} style={{ cursor, ...(place && !place.right && place.split.x ? { width: place.split.x } : {}), ...(place && !place.bottom && place.split.y ? { height: place.split.y } : {}) }} role="grid" aria-label={`Spreadsheet grid — ${sheet.name}${place ? `, ${PANE_NAMES[id]} pane` : ''}`} aria-rowcount={MAX_ROWS} aria-colcount={MAX_COLS} aria-multiselectable="true">
        <canvas ref={baseRef} className="grid-canvas" aria-hidden="true" />
        <canvas ref={flashRef} className="grid-canvas" style={{ pointerEvents: 'none' }} aria-hidden="true" />
        <canvas
          ref={overRef}
          className="grid-canvas grid-overlay"
          onPointerDown={(e) => void onPointerDown(e)}
          onMouseDown={(e) => {
            // keep focus in the cell editor / formula bar while pointing at cells
            e.preventDefault()
            if (!useUi.getState().editing) sinkRef.current?.focus({ preventScroll: true })
          }}
          onPointerMove={onPointerMove}
          onPointerUp={onPointerUp}
          onPointerCancel={cancelDrag}
          onLostPointerCapture={() => { if (drag.current) cancelDrag() }}
          onPointerLeave={() => {
            if (hoverTimer.current) window.clearTimeout(hoverTimer.current)
            setHoverTip(null)
            leaveCard()
          }}
          onDoubleClick={onDoubleClick}
          onContextMenu={onContextMenu}
          aria-hidden="true"
        />
        <div role="row" aria-rowindex={selection.active.row + 1} className="grid-a11y-row">
        <div role="gridcell" aria-colindex={selection.active.col + 1} aria-selected="true" aria-label={announcement}>
        <textarea
          ref={sinkRef}
          className="grid-focus-sink"
          aria-label="Grid input"
          aria-describedby={active ? 'grid-active-description' : undefined}
          onKeyDown={onKeyDown}
          onInput={onInput}
          onCompositionEnd={onCompositionEnd}
          autoComplete="off"
          spellCheck={false}
          tabIndex={active ? 0 : -1}
        />
        </div>
        </div>
        {active && <span id="grid-active-description" className="visually-hidden" role="status" aria-live="polite" aria-atomic="true">{announcement}</span>}
        {active && editing && editing.sheetId === sheet.id && <CellEditor />}
        {sheet.props.view === 'pageLayout' && <PageHeaders />}
        <ObjectLayer />
        {active && <>
          <CommentLayer />
          <GridOverlays />
          <AuditLayer />
          <QuickAnalysisButton />
          <TotalsButton />
        </>}
        <ResizeTip setter={resizeTip} />
        <Exit>{hoverTip && (
          <div className="hover-tip" style={{ left: hoverTip.x, top: hoverTip.y, position: 'fixed' }} data-motion="fade" data-state="open">
            {hoverTip.text}
          </div>
        )}</Exit>
      </div>
      {(!place || place.right || !place.split.x) && <Scrollbar orientation="vertical" size={paneH} extent={ext.maxY + paneH} pos={scrollState.y} onScroll={(p) => setScroll(scroll.current.x, p)} box={splittable && !sheet.props.split?.y && <SplitBox axis="y" />} />}
      {(!place || place.bottom || !place.split.y) && <Scrollbar orientation="horizontal" size={paneW} extent={ext.maxX + paneW} pos={scrollState.x} onScroll={(p) => setScroll(p, scroll.current.y)} box={splittable && !sheet.props.split?.x && <SplitBox axis="x" />} />}
      {!place && <div className="scroll-corner" />}
      {!place && <ChartSheetView />}
    </div>
    </PaneContext>
  )
}

function onSelectionBorder(vp: Viewport, r: RangeAddress, x: number, y: number): boolean {
  return onRangeBorder(vp, r, x, y)
}

/** Spill range for a cell that is (or belongs to) a dynamic-array result. */
function spillRange(sheet: import('@core/model/sheet').Sheet, a: CellAddress): RangeAddress | null {
  const c = sheet.cells.peek(a.row * MAX_COLS + a.col)
  const parent = c?.spillParent ?? (c?.formula !== undefined ? a : null)
  if (!parent) return null
  const isChild = (r: number, col: number) => {
    const x = sheet.cells.peek(r * MAX_COLS + col)?.spillParent
    return !!x && x.row === parent.row && x.col === parent.col
  }
  let endC = parent.col
  while (endC + 1 < MAX_COLS && isChild(parent.row, endC + 1) && endC - parent.col < 16384) endC++
  let endR = parent.row
  while (endR + 1 < MAX_ROWS && isChild(endR + 1, parent.col) && endR - parent.row < 1_000_000) endR++
  if (endC === parent.col && endR === parent.row) return null
  return { start: parent, end: { row: endR, col: endC } }
}
