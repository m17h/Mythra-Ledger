/**
 * Notes and comment cards over the grid. Notes that are kept in view stand on the sheet like other
 * objects (in every pane, scrolled with it); what shows under the mouse stands beside its cell.
 */
import { useEffect, useLayoutEffect, useRef, useState, useSyncExternalStore } from 'react'
import { createPortal } from 'react-dom'
import { Baseline, Bold, Italic, PaintBucket, Underline } from 'lucide-react'
import { boxAt, isThread, noteBox, NOTE_FILL, NOTE_FONT, noteRect, type NoteLook } from '@core/comments'
import { cellKey, formatAddress, keyToAddress } from '@core/model/address'
import { segments } from '@core/model/richText'
import { cssFamily, resolveColor } from '@core/model/theme'
import type { Comment, FontStyle, NoteBox } from '@core/model/types'
import type { Sheet } from '@core/model/sheet'
import { cmd } from '../host/cmd'
import { hostFor } from '../host/current'
import { focusGrid, focusKeeper, gridCtl, subscribeViewport, viewportTick } from '../grid/controller'
import { cellInPane, cellRect, panes, type Pane, type Viewport } from '../grid/layout'
import { openMenu } from '../menus/menus'
import { paneShift } from '../objects/placement'
import { axesAt1 } from '../objects/scene'
import { attempt } from '../objects/objectEdit'
import { useDoc } from '../state/doc'
import { RButton, RColor, RCombo } from '../toolbar/controls'
import { familyOf, FONT_SIZES, FONTS } from '../toolbar/fonts'
import { useUi, type MenuItem } from '../state/ui'
import { editNote, saveNote } from './actions'
import { samePlace, useComments, type CommentPlace } from './state'
import { ThreadView } from './ThreadView'
import './comments.css'

export function CommentLayer(): React.JSX.Element | null {
  useSyncExternalStore(subscribeViewport, viewportTick)
  const wb = useDoc((s) => s.workbook), sheetId = useDoc((s) => s.activeSheetId)
  useDoc((s) => s.version)
  const { allNotes, note, card, pane } = useComments(), editing = useUi((s) => !!s.editing)
  const vp = gridCtl.current?.viewport(), sheet = wb.getSheet(sheetId)
  if (!vp || !sheet || sheet.props.chartSheet) return null
  const at = <T extends CommentPlace>(p: T | null) => (p && p.sheetId === sheetId ? p : null), mine = at(note), open = editing ? null : at(card)
  const shown: { place: CommentPlace; note: Comment | undefined }[] = []
  for (const [key, c] of sheet.comments) if (!isThread(c) && (allNotes || c.visible) && !(mine && key === cellKey(mine.row, mine.col))) shown.push({ place: { sheetId, ...keyToAddress(key) }, note: c })
  // The one being used is on top.
  if (mine && !isThread(sheet.comments.get(cellKey(mine.row, mine.col)))) shown.push({ place: mine, note: sheet.comments.get(cellKey(mine.row, mine.col)) })
  const there = open && sheet.comments.get(cellKey(open.row, open.col))
  return (
    <>
      {shown.length > 0 && <div className="cm-layer">{panes(vp).map((p, i) => <NotePane key={i} vp={vp} {...onPage(vp, p, shown)} sheet={sheet} used={mine} />)}</div>}
      {open && !there && !open.hover && <Card vp={vp} place={open}><ThreadView place={open} comment={undefined} onClose={close} /></Card>}
      {open && there && isThread(there) && !pane && <Card vp={vp} place={open} hover={open.hover}><ThreadView place={open} comment={there} write={open.write} onClose={open.hover ? undefined : close} /></Card>}
      {open?.hover && there && !isThread(there) && !there.visible && !allNotes && !samePlace(mine, open) && <Card vp={vp} place={open} hover quiet><NoteTip note={there} zoom={vp.geom.zoom} /></Card>}
    </>
  )
}
const close = () => { useComments.setState({ card: null }); focusGrid() }

/** Beside the cell: on its right, or on its left where there is no room. */
function Card({ vp, place, hover, quiet, children }: { vp: Viewport; place: CommentPlace; hover?: boolean; quiet?: boolean; children: React.ReactNode }): React.JSX.Element {
  const root = useRef<HTMLDivElement>(null), [at, setAt] = useState<{ left: number; top: number } | null>(null)
  const sheet = useDoc.getState().workbook.getSheet(place.sheetId), m = sheet?.mergeAt(place.row, place.col), a = cellRect(vp, place.row, place.col), z = m ? cellRect(vp, m.end.row, m.end.col) : a
  const box = { x: a.x, y: a.y, r: z.x + z.w }
  useLayoutEffect(() => {
    const el = root.current!, host = el.parentElement!.getBoundingClientRect(), put = () => {
      const left = host.left + box.r + 8 + el.offsetWidth < window.innerWidth - 8 ? box.r + 8 : Math.max(4, box.x - el.offsetWidth - 8)
      const top = Math.max(4, Math.min(box.y, window.innerHeight - 8 - host.top - el.offsetHeight))
      setAt((o) => (o && o.left === left && o.top === top ? o : { left, top }))
    }
    put()
    const sized = new ResizeObserver(put)
    sized.observe(el)
    return () => sized.disconnect()
  }, [box.x, box.y, box.r])
  return (
    <div ref={root} className={`cm-card${quiet ? ' quiet' : ''}`} style={{ left: at?.left ?? 0, top: at?.top ?? 0, opacity: at ? undefined : 0 }} data-comment-card=""
      onKeyDown={(e) => { e.stopPropagation(); if (e.key === 'Escape') { e.preventDefault(); close() } }}
      onPointerDown={() => { if (hover && !quiet) useComments.setState({ card: { sheetId: place.sheetId, row: place.row, col: place.col } }) }}
      onPointerEnter={keepCard} onPointerLeave={() => { if (hover) leaveCard() }}>
      {children}
    </div>
  )
}

// ---- under the mouse ------------------------------------------------------------------------------

let leaving = 0
export function keepCard(): void { window.clearTimeout(leaving); leaving = 0 }
/** The mouse left the cell or the card: there is a moment to get from one to the other. */
export function leaveCard(): void {
  if (leaving || !useComments.getState().card?.hover) return
  leaving = window.setTimeout(() => { leaving = 0; if (useComments.getState().card?.hover) useComments.setState({ card: null }) }, 250)
}
/** The mouse rests on a cell with a comment or note. */
export function hoverCard(p: CommentPlace): void {
  keepCard()
  const { card, pane } = useComments.getState()
  if (card && (!card.hover || samePlace(card, p))) return
  if (pane && isThread(useDoc.getState().workbook.getSheet(p.sheetId)?.comments.get(cellKey(p.row, p.col)))) return
  useComments.setState({ card: { ...p, hover: true } })
}

// ---- notes ----------------------------------------------------------------------------------------

/** Notes are written in Tahoma 9; black there is whatever shows on the note. */
function Words({ note, zoom }: { note: Comment; zoom: number }): React.JSX.Element {
  if (!note.rich) return <>{note.text}</>
  return <>{segments(note.text, note.rich.runs).map((s, i) => {
    const f = s.font ?? {}
    return <span key={i} style={{ fontFamily: f.name && cssFamily(f.name), fontSize: f.size && (f.size * 4 * zoom) / 3, fontWeight: f.bold ? 700 : undefined, fontStyle: f.italic ? 'italic' : undefined, textDecoration: [f.underline && 'underline', f.strike && 'line-through'].filter(Boolean).join(' ') || undefined, color: f.color && f.color !== '#000000' ? f.color : undefined, verticalAlign: f.vertAlign === 'superscript' ? 'super' : f.vertAlign === 'subscript' ? 'sub' : undefined }}>{s.text}</span>
  })}</>
}
const lookOf = (note: Comment | undefined, zoom: number): React.CSSProperties => ({ fontSize: 12 * zoom, ...(note?.fill ? { background: note.fill, color: '#000000' } : {}) })

function NoteTip({ note, zoom }: { note: Comment; zoom: number }): React.JSX.Element {
  const b = noteBox(note), z = Math.max(1, zoom)
  return (
    <div className="cm-note tip" style={{ ...lookOf(note, z), minWidth: Math.min(b.w * z, 480), maxWidth: Math.max(320, b.w * z), minHeight: note.box ? Math.min(b.h * z, 320) : 0 }}>
      {note.author && !note.text.startsWith(note.author) && <b className="cm-note-by">{note.author}:</b>}
      <Words note={note} zoom={z} />
    </div>
  )
}

/** In Page Layout view a note lies whole beside its cell, over margins and the next page. */
const onPage = <T extends { place: CommentPlace }>(vp: Viewport, pane: Pane, shown: T[]): { pane: Pane; shown: T[] } => {
  const { headerW: x, headerH: y } = vp.geom
  return pane.page ? { pane: { ...pane, clip: { x, y, w: vp.width - x, h: vp.height - y } }, shown: shown.filter(({ place }) => cellInPane(vp, pane, place.row, place.col)) } : { pane, shown }
}

function NotePane({ vp, pane, sheet, shown, used }: { vp: Viewport; pane: Pane; sheet: Sheet; shown: { place: CommentPlace; note: Comment | undefined }[]; used: (CommentPlace & { edit?: boolean }) | null }): React.JSX.Element {
  const { tx, ty } = paneShift(vp, pane), ox = pane.clip.x - tx, oy = pane.clip.y - ty
  return (
    <div className="obj-sel-pane" style={{ left: pane.clip.x, top: pane.clip.y, width: pane.clip.w, height: pane.clip.h }}>
      {shown.map(({ place, note }) => <NoteOnSheet key={`${place.row},${place.col}`} vp={vp} pane={pane} sheet={sheet} place={place} note={note} used={samePlace(used, place)} edit={samePlace(used, place) && !!used?.edit && cellInPane(vp, pane, place.row, place.col)} ox={ox} oy={oy} />)}
    </div>
  )
}

const GRIPS = ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w'] as const
function NoteOnSheet({ vp, pane, sheet, place, note, used, edit, ox, oy }: { vp: Viewport; pane: Pane; sheet: Sheet; place: CommentPlace; note: Comment | undefined; used: boolean; edit: boolean; ox: number; oy: number }): React.JSX.Element | null {
  const g = vp.geom, zoom = g.zoom, [drag, setDrag] = useState<{ box: NoteBox; of: Comment | undefined } | null>(null), [fill, setFill] = useState<string | null | undefined>(undefined)
  useEffect(() => { if (!edit) setFill(undefined) }, [edit])
  if (g.cols.size(place.col) <= 0 || g.rows.size(place.row) <= 0) return null
  const now = drag && drag.of === note ? { box: drag.box } : note ?? {}, b = noteBox(now)
  const right = g.cols.offset(place.col) + g.cols.size(place.col), top = g.rows.offset(place.row)
  const x = Math.max(0, right + b.dx * zoom) - ox, y = Math.max(0, top + b.dy * zoom) - oy, w = b.w * zoom, h = b.h * zoom, cx = right - ox, cy = top - oy
  const l = Math.min(x, cx) - 8, t = Math.min(y, cy) - 8, r = Math.max(x + w, cx) + 8, d = Math.max(y + h, cy) + 8
  if (l > pane.clip.w || t > pane.clip.h || r < 0 || d < 0) return null

  const start = (e: React.PointerEvent, grip: (typeof GRIPS)[number] | 'move') => {
    if (e.button !== 0) return
    e.preventDefault(); e.stopPropagation()
    useComments.setState({ note: { sheetId: place.sheetId, row: place.row, col: place.col }, card: null })
    if (!note) return
    const at1 = axesAt1(sheet, g), from = noteRect(note, place.row, place.col, at1), x0 = e.clientX, y0 = e.clientY
    let next: NoteBox | null = null
    const move = (m: PointerEvent) => {
      const dx = (m.clientX - x0) / zoom, dy = (m.clientY - y0) / zoom
      if (!next && Math.hypot(dx, dy) * zoom < 3) return
      const r = { ...from }
      if (grip === 'move') { r.x = Math.max(0, r.x + dx); r.y = Math.max(0, r.y + dy) } else {
        if (grip.includes('e')) r.w = Math.max(24, r.w + dx)
        if (grip.includes('s')) r.h = Math.max(16, r.h + dy)
        if (grip.includes('w')) { const q = Math.min(r.w - 24, Math.max(-r.x, dx)); r.x += q; r.w -= q }
        if (grip.includes('n')) { const q = Math.min(r.h - 16, Math.max(-r.y, dy)); r.y += q; r.h -= q }
      }
      next = boxAt(r, place.row, place.col, at1)
      setDrag({ box: next, of: note })
    }
    const end = () => { window.removeEventListener('pointermove', move); window.removeEventListener('pointerup', up); window.removeEventListener('pointercancel', cancel); window.removeEventListener('keydown', key, true) }
    const cancel = () => { end(); setDrag(null) }
    const key = (k: KeyboardEvent) => { if (k.key === 'Escape') { k.preventDefault(); k.stopPropagation(); cancel() } }
    const up = () => {
      end()
      const box = next
      if (!box) return
      const wb = useDoc.getState().workbook
      // The document host answers a little later: until then it stays where it was put.
      if (hostFor(wb)) window.setTimeout(() => setDrag(null), 1500)
      else setDrag(null)
      attempt(() => cmd.setNoteBox(wb, place.sheetId, place, box, { label: grip === 'move' ? 'Move note' : 'Resize note' }))
    }
    window.addEventListener('pointermove', move); window.addEventListener('pointerup', up); window.addEventListener('pointercancel', cancel); window.addEventListener('keydown', key, true)
  }
  const menu = (e: React.MouseEvent) => {
    e.preventDefault(); e.stopPropagation()
    const wb = useDoc.getState().workbook, items: MenuItem[] = [
      { label: 'Edit Note', action: () => editNote(place) },
      { label: note?.visible ? 'Hide Note' : 'Keep Note in View', action: () => attempt(() => cmd.showNotes(wb, place.sheetId, [place], !note?.visible)) },
      { label: 'Delete Note', action: () => attempt(() => cmd.setNote(wb, place.sheetId, place, '')) }
    ]
    if (note) openMenu(e.clientX, e.clientY, items)
  }
  // From the cell's corner to the nearest corner of the note.
  const tx = cx < x + w / 2 ? x : x + w, tyy = cy < y + h / 2 ? y : y + h
  return (
    <>
      <svg className="cm-line" style={{ left: l, top: t, width: r - l, height: d - t }}><line x1={cx - l} y1={cy - t} x2={tx - l} y2={tyy - t} /></svg>
      <div className={`cm-note on-sheet${used ? ' used' : ''}`} style={{ left: x, top: y, width: w, height: h, ...lookOf(edit && fill !== undefined ? { text: '', ...note, fill: fill ?? undefined } : note, zoom) }} role="note" aria-label={`Note on ${formatAddress(place)}`} data-note={formatAddress(place)} onPointerDown={(e) => start(e, 'move')} onContextMenu={menu} onDoubleClick={(e) => { e.stopPropagation(); editNote(place) }}>
        {edit ? <NoteEditor place={place} note={note} zoom={zoom} onFill={setFill} /> : <div className="cm-note-words" onPointerDown={(e) => { if (e.button !== 0) return; e.preventDefault(); e.stopPropagation(); editNote(place) }}>{note && <Words note={note} zoom={zoom} />}</div>}
        {used && note && GRIPS.map((k) => <i key={k} className={`cm-grip ${k}`} onPointerDown={(e) => start(e, k)} />)}
      </div>
    </>
  )
}

/** Text, font and colour are taken over when the note is left. */
function NoteEditor({ place, note, zoom, onFill }: { place: CommentPlace; note: Comment | undefined; zoom: number; onFill: (fill: string | null) => void }): React.JSX.Element {
  const box = useRef<HTMLTextAreaElement>(null), text = useRef(note?.text ?? ''), root = useRef<HTMLDivElement>(null), tools = useRef<HTMLDivElement>(null)
  const [look, setLook] = useState<NoteLook>({}), kept = useRef(look)
  kept.current = look
  const font: FontStyle = { ...NOTE_FONT, ...note?.rich?.runs[0]?.font, ...look.font }, paint = look.fill === undefined ? note?.fill : look.fill ?? undefined
  const change = (patch: Partial<FontStyle>) => { setLook((l) => ({ ...l, font: { ...l.font, ...patch } })); box.current?.focus({ preventScroll: true }) }
  // Notes know no theme colours.
  const plain = (c: string | undefined) => c && resolveColor(c, useDoc.getState().workbook.theme.colors)
  // Above the note, or below it where there is no room; always inside the window.
  useLayoutEffect(() => {
    const t = tools.current, at = root.current?.parentElement?.getBoundingClientRect(), grid = root.current?.closest('.grid-host')?.getBoundingClientRect()
    if (!t || !at || !grid) return
    t.style.left = `${Math.max(4, Math.min(window.innerWidth - t.offsetWidth - 4, at.left))}px`
    t.style.top = `${at.top - t.offsetHeight - 8 >= grid.top ? at.top - t.offsetHeight - 8 : Math.min(window.innerHeight - t.offsetHeight - 4, at.bottom + 8)}px`
  })
  useEffect(() => {
    const el = box.current!, was = text.current
    // The grid would take the focus back when a cell is selected by the way here.
    const keep = () => { el.focus({ preventScroll: true }); return true }
    focusKeeper.current = keep
    keep()
    el.setSelectionRange(el.value.length, el.value.length)
    return () => {
      if (focusKeeper.current === keep) focusKeeper.current = null
      const { font: f, fill } = kept.current, done = f || fill !== undefined ? kept.current : undefined
      if (text.current !== was || (done && was)) saveNote(place, text.current, done)
    }
  // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [])
  const leave = () => { if (focusKeeper.current) focusKeeper.current = null; useComments.setState((s) => (samePlace(s.note, place) ? { note: null } : {})) }
  return (
    <div ref={root} className="cm-note-edit" onPointerDown={(e) => e.stopPropagation()}
      onBlur={(e) => { const to = e.relatedTarget as Element | null; if (document.hasFocus() && !root.current?.contains(to) && !tools.current?.contains(to) && !to?.closest('.floating-layer')) leave() }}>
    {createPortal(<div ref={tools} className="mini-toolbar cm-note-tools" role="toolbar" aria-label="Format note">
      <RCombo label="Font" width={112} value={font.name ?? ''} options={FONTS} family={familyOf} onCommit={(v) => change({ name: v })} />
      <RCombo label="Font Size" width={48} value={String(font.size ?? '')} options={FONT_SIZES} onCommit={(v) => { const n = Number(v.replace(',', '.')); if (n >= 1 && n <= 409) change({ size: n }) }} />
      <RButton icon={Bold} label="Bold" onClick={() => change({ bold: !font.bold })} active={!!font.bold} />
      <RButton icon={Italic} label="Italic" onClick={() => change({ italic: !font.italic })} active={!!font.italic} />
      <RButton icon={Underline} label="Underline" onClick={() => change({ underline: font.underline ? undefined : 'single' })} active={!!font.underline} />
      <RColor icon={Baseline} label="Font Color" onPick={(c) => change({ color: plain(c) })} initial="#FF0000" noneLabel="Automatic" value={font.color} />
      <RColor icon={PaintBucket} label="Note Color" onPick={(c) => { const fill = plain(c) ?? null; setLook((l) => ({ ...l, fill })); onFill(fill) }} initial="#C8E6FF" noneLabel="Automatic" value={paint ?? NOTE_FILL} />
    </div>, document.body)}
    <textarea ref={box} className="cm-note-words" aria-label={`Note on ${formatAddress(place)}`} defaultValue={text.current} maxLength={32767} spellCheck={false} style={{ fontFamily: font.name && cssFamily(font.name), fontSize: ((font.size ?? NOTE_FONT.size) * 4 * zoom) / 3, fontWeight: font.bold ? 700 : undefined, fontStyle: font.italic ? 'italic' : undefined, textDecoration: font.underline ? 'underline' : undefined, color: font.color && font.color !== '#000000' ? font.color : undefined }}
      onChange={(e) => { text.current = e.target.value }} onPointerDown={(e) => e.stopPropagation()} onContextMenu={(e) => e.stopPropagation()}
      onKeyDown={(e) => {
        e.stopPropagation()
        const c = (e.ctrlKey || e.metaKey) && !e.altKey && !e.shiftKey ? e.key.toLowerCase() : ''
        if (e.key === 'Escape') { e.preventDefault(); leave(); focusGrid() }
        else if (c === 'b' || c === 'i' || c === 'u') { e.preventDefault(); change(c === 'b' ? { bold: !font.bold } : c === 'i' ? { italic: !font.italic } : { underline: font.underline ? undefined : 'single' }) }
      }} />
    </div>
  )
}
