/** Page Layout view: headers and footers of the pages on screen, edited where they stand. */
import { useEffect, useLayoutEffect, useRef, useState, useSyncExternalStore } from 'react'
import { Bold, Italic, Underline } from 'lucide-react'
import { formatHeaderFooter, joinSections, putLook, readFields, showFields, splitSections, takeLook, type HfRun, type Section, type SectionLook } from '@core/print/headerFooter'
import { headerKind, pageOfCell } from '@core/print/pageGrid'
import { cssFamily } from '@core/model/theme'
import type { PrintSettings } from '@core/model/types'
import { focusGrid, gridCtl, subscribeViewport, viewportTick } from '../grid/controller'
import { papers } from '../grid/pageLayout'
import { attempt } from '../objects/objectEdit'
import { printCmd } from '../host/cmd'
import { untitledName } from '../recovery/autorecover'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { pagePreviewOf } from './pageBreaks'
import { fileNameOf } from './printJob'

type Where = 'header' | 'footer'
type Key = 'header' | 'footer' | 'firstHeader' | 'firstFooter' | 'evenHeader' | 'evenFooter'
interface Editing { page: string; where: Where; section: Section }
const SECTIONS: Section[] = ['left', 'center', 'right']
const NAMES: Record<Section, string> = { left: 'Left', center: 'Center', right: 'Right' }
const KEYS: Record<'normal' | 'first' | 'even', Record<Where, Key>> = { normal: { header: 'header', footer: 'footer' }, first: { header: 'firstHeader', footer: 'firstFooter' }, even: { header: 'evenHeader', footer: 'evenFooter' } }
const TITLES: Record<Key, string> = { header: 'Header', footer: 'Footer', firstHeader: 'First Page Header', firstFooter: 'First Page Footer', evenHeader: 'Even Page Header', evenFooter: 'Even Page Footer' }
const FIELDS: [string, string][] = [['Page Number', '&[Page]'], ['Number of Pages', '&[Pages]'], ['Date', '&[Date]'], ['Time', '&[Time]'], ['File Path', '&[Path]&[File]'], ['File Name', '&[File]'], ['Sheet Name', '&[Tab]']]
const SIZES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36, 48, 72]
/** Headers keep this distance to the sides when they do not follow the margins. */
const INSET = 0.7

const px = (pt: number, k: number) => (pt * 4 * k) / 3
const styleOf = (r: Partial<HfRun>, k: number): React.CSSProperties => ({
  fontFamily: r.font && cssFamily(r.font), fontSize: r.size && px(r.size, k), fontWeight: r.bold === undefined ? undefined : r.bold ? 700 : 400, fontStyle: r.italic ? 'italic' : undefined,
  textDecoration: [r.underline && 'underline', r.strike && 'line-through'].filter(Boolean).join(' ') || undefined, color: r.color, verticalAlign: r.vertAlign === 'superscript' ? 'super' : r.vertAlign === 'subscript' ? 'sub' : undefined
})
const lookStyle = (l: SectionLook, k: number): React.CSSProperties => styleOf({ font: l.font, size: l.size ?? 11, bold: l.bold, italic: l.italic, underline: !!l.underline, strike: l.strike, color: l.color && /^[0-9A-F]{6}$/.test(l.color) ? `#${l.color}` : undefined }, k)

export function PageHeaders(): React.JSX.Element | null {
  useSyncExternalStore(subscribeViewport, viewportTick)
  const wb = useDoc((s) => s.workbook), sheetId = useDoc((s) => s.activeSheetId), version = useDoc((s) => s.version), filePath = useDoc((s) => s.filePath)
  const cellEdit = useUi((s) => !!s.editing)
  const [editing, setEditing] = useState<Editing | null>(null), box = useRef<HTMLDivElement>(null)
  useEffect(() => setEditing(null), [sheetId, wb])
  // The wheel over a header scrolls the sheet.
  useEffect(() => {
    const el = box.current
    if (!el) return
    const onWheel = (e: WheelEvent) => { e.preventDefault(); el.parentElement?.querySelector('.grid-overlay')?.dispatchEvent(new WheelEvent('wheel', e)) }
    el.addEventListener('wheel', onWheel, { passive: false })
    return () => el.removeEventListener('wheel', onWheel)
  }, [])
  const sheet = wb.getSheet(sheetId), vp = gridCtl.current?.viewport(), pages = vp?.geom.pages
  if (!sheet) return null
  const print: PrintSettings = sheet.props.print ?? {}, { layout } = pagePreviewOf(sheet, version)
  const file = filePath ? fileNameOf(filePath) : untitledName(wb) ?? 'Book1', now = new Date()
  const k = (pages?.zoom ?? 1) * (print.hfScaleWithDoc !== false ? layout.scale : 1), inch = 96 * (pages?.zoom ?? 1), m = layout.margins
  const [left, right] = print.hfAlignWithMargins !== false ? [m.left, m.right] : [INSET, INSET]
  const set = (patch: Partial<PrintSettings>) => attempt(() => printCmd.setPrintSettings(wb, sheetId, patch))
  const shown = vp && pages ? papers(vp).flatMap((p) => {
    const place = pageOfCell(layout, pages.rows.starts[p.row], pages.cols.starts[p.col]) ?? (!layout.areas.length && !p.row && !p.col ? { index: 0, count: 1 } : null)
    return place ? [{ ...p, ...place }] : []
  }) : []
  const current = editing && shown.find((p) => `${p.row},${p.col}` === editing.page), keyOf = (index: number, where: Where) => KEYS[headerKind(print, index)][where]
  const editKey = editing && current ? keyOf(current.index, editing.where) : null

  return (
    <div ref={box} className="pl-layer" style={{ left: vp?.geom.headerW ?? 0, top: vp?.geom.headerH ?? 0 }}>
      {vp && shown.map(({ row, col, paper, index, count }) => (['header', 'footer'] as Where[]).map((where) => {
        const key = keyOf(index, where), at = where === 'header', gap = (at ? m.header : m.footer) * inch, room = Math.max(16, (at ? m.top : m.bottom) * inch - gap), page = `${row},${col}`
        const y = paper.y - vp.geom.headerH, text = formatHeaderFooter(print[key], { page: index + (print.firstPageNumber ?? 1), pages: count, sheet: sheet.name, file, path: filePath, now })
        const open = editing?.page === page && editing.where === where ? editing.section : null
        return (
          <div key={`${page}${where}`} className={`pl-hf pl-${where}${open ? ' open' : ''}`} style={{ left: paper.x - vp.geom.headerW + left * inch, width: Math.max(30, paper.w - (left + right) * inch), fontSize: px(11, k), ...(at ? { top: y + gap, minHeight: room } : { bottom: vp.height - vp.geom.headerH - y - paper.h + gap, minHeight: room }) }}>
            {SECTIONS.map((s) => open === s
              ? <SectionEditor key={key + s} raw={splitSections(print[key])[s]} label={`${TITLES[key]}, ${NAMES[s]} Section`} section={s} k={k}
                  onSave={(raw) => set({ [key]: joinSections({ ...splitSections(print[key]), [s]: raw }) || undefined })}
                  onMove={(d) => { const i = SECTIONS.indexOf(s) + d; setEditing(i >= 0 && i < 3 ? { page, where, section: SECTIONS[i] } : { page, where: at ? 'footer' : 'header', section: d > 0 ? 'left' : 'right' }) }}
                  onClose={(back) => { setEditing((e) => (e?.page === page && e.where === where && e.section === s ? null : e)); if (back) focusGrid() }}
                  options={<>
                    <Check label="Different First Page" on={!!print.differentFirst} set={(v) => set({ differentFirst: v || undefined })} />
                    <Check label="Different Odd and Even Pages" on={!!print.differentOddEven} set={(v) => set({ differentOddEven: v || undefined })} />
                    <Check label="Scale with Document" on={print.hfScaleWithDoc !== false} set={(v) => set({ hfScaleWithDoc: v ? undefined : false })} />
                    <Check label="Align with Page Margins" on={print.hfAlignWithMargins !== false} set={(v) => set({ hfAlignWithMargins: v ? undefined : false })} />
                  </>} />
              : <button key={s} type="button" tabIndex={-1} className={`pl-section pl-${s}`} aria-label={`${TITLES[key]}, ${NAMES[s]} Section`} title={`${TITLES[key]}: click to edit`} disabled={cellEdit} onClick={() => setEditing({ page, where, section: s })}>
                  {text[s].length ? text[s].map((r, i) => <span key={i} style={styleOf(r, k)}>{r.text}</span>) : s === 'center' && !text.left.length && !text.right.length && <span className="pl-add">Add {TITLES[key].toLowerCase()}</span>}
                </button>)}
          </div>
        )
      }))}
      {editKey && <span className="visually-hidden" role="status">{`Editing ${TITLES[editKey].toLowerCase()}`}</span>}
    </div>
  )
}

const Check = ({ label, on, set }: { label: string; on: boolean; set(v: boolean): void }) => <label className="pl-check"><input type="checkbox" checked={on} onChange={(e) => set(e.target.checked)} />{label}</label>

function SectionEditor({ raw, label, section, k, onSave, onMove, onClose, options }: { raw: string; label: string; section: Section; k: number; onSave(raw: string): void; onMove(by: 1 | -1): void; onClose(back: boolean): void; options: React.ReactNode }): React.JSX.Element {
  const [draft, setDraft] = useState(() => { const { look, text } = takeLook(raw); return { look, text: showFields(text) } }), start = useRef(raw)
  const root = useRef<HTMLDivElement>(null), area = useRef<HTMLTextAreaElement>(null), now = useRef(draft), done = useRef(false), save = useRef(onSave)
  now.current = draft; save.current = onSave
  const commit = () => { const next = putLook(now.current.look, readFields(now.current.text)); if (!done.current && next !== start.current && (now.current.text || start.current)) { start.current = next; save.current(next) } }
  useEffect(() => { area.current?.focus({ preventScroll: true }); area.current?.select() }, [])
  // Scrolled off the screen while typing: what was typed counts.
  const last = useRef(commit)
  last.current = commit
  useEffect(() => () => last.current(), [])
  useEffect(() => { const el = area.current; if (el) { el.style.height = '0'; el.style.height = `${el.scrollHeight}px` } }, [draft, k])
  // The tools stand beside the text, inside the window.
  const tools = useRef<HTMLDivElement>(null)
  useLayoutEffect(() => {
    const t = tools.current, at = root.current?.getBoundingClientRect()
    if (!t || !at) return
    const w = t.offsetWidth, h = t.offsetHeight, below = at.bottom + 8 + h < window.innerHeight - 30
    t.style.left = `${Math.max(8, Math.min(window.innerWidth - w - 8, at.left + at.width / 2 - w / 2))}px`
    t.style.top = `${below ? at.bottom + 8 : Math.max(8, at.top - h - 8)}px`
  })
  const patch = (look: Partial<SectionLook>) => setDraft((d) => ({ ...d, look: { ...d.look, ...look } }))
  const insert = (code: string) => {
    const el = area.current!, a = el.selectionStart, b = el.selectionEnd
    setDraft((d) => ({ ...d, text: d.text.slice(0, a) + code + d.text.slice(b) }))
    requestAnimationFrame(() => { el.focus(); el.setSelectionRange(a + code.length, a + code.length) })
  }
  const { look } = draft
  return (
    <div ref={root} className={`pl-edit pl-${section}`} onPointerDown={(e) => e.stopPropagation()}
      onBlur={(e) => { if (!root.current?.contains(e.relatedTarget as Node)) { commit(); done.current = true; onClose(false) } }}
      onKeyDown={(e) => {
        e.stopPropagation()
        if (e.key === 'Escape') { e.preventDefault(); done.current = true; onClose(true) }
        else if (e.key === 'Tab' && e.target === area.current) { e.preventDefault(); commit(); done.current = true; onMove(e.shiftKey ? -1 : 1) }
        else if ((e.ctrlKey || e.metaKey) && !e.altKey && /^[biu]$/i.test(e.key)) { e.preventDefault(); const c = e.key.toLowerCase(); patch(c === 'b' ? { bold: !look.bold || undefined } : c === 'i' ? { italic: !look.italic || undefined } : { underline: look.underline ? undefined : 'U' }) }
        else if ((e.ctrlKey || e.metaKey) && e.key === 'Enter') { e.preventDefault(); commit(); done.current = true; onClose(true) }
      }}>
      <textarea ref={area} aria-label={label} value={draft.text} rows={1} spellCheck={false} style={lookStyle(look, k)} onChange={(e) => { const text = e.target.value; setDraft((d) => ({ ...d, text })) }} />
      <div ref={tools} className="pl-tools" role="toolbar" aria-label={label} onMouseDown={(e) => { if (!(e.target as Element).closest('select, input, label')) e.preventDefault() }}>
        <div className="pl-row">
          <button type="button" className="icon-btn" aria-label="Bold" title="Bold (Ctrl+B)" aria-pressed={!!look.bold} onClick={() => patch({ bold: !look.bold || undefined })}><Bold size={14} /></button>
          <button type="button" className="icon-btn" aria-label="Italic" title="Italic (Ctrl+I)" aria-pressed={!!look.italic} onClick={() => patch({ italic: !look.italic || undefined })}><Italic size={14} /></button>
          <button type="button" className="icon-btn" aria-label="Underline" title="Underline (Ctrl+U)" aria-pressed={!!look.underline} onClick={() => patch({ underline: look.underline ? undefined : 'U' })}><Underline size={14} /></button>
          <select aria-label="Font size" title="Font Size" value={look.size ?? 11} onChange={(e) => { patch({ size: Number(e.target.value) }); area.current?.focus() }}>{[...new Set([...SIZES, look.size ?? 11])].sort((a, b) => a - b).map((s) => <option key={s}>{s}</option>)}</select>
          {FIELDS.map(([name, code]) => <button key={name} type="button" className="btn" title={`Insert ${name}`} onClick={() => insert(code)}>{name}</button>)}
        </div>
        <div className="pl-row" onChangeCapture={commit}>{options}</div>
      </div>
    </div>
  )
}
