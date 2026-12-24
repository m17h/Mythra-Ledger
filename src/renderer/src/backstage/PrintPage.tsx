/**
 * File › Print (Excel-like): print settings on the left, a paginated preview on the right. The
 * preview shows exactly the pages that Print / Save as PDF output (same layout and markup). Changing
 * orientation, paper, margins or scaling here edits the active sheet's page setup (undoable).
 */
import { useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react'
import { ChevronLeft, ChevronRight, FileDown, Printer, Maximize2, Minimize2 } from 'lucide-react'
import { printCmd as printCmd } from '../host/cmd'
import { MARGIN_PRESETS, PAPERS, marginPresetOf, paperOf } from '@core/print/paper'
import { isFitToPage } from '@core/print/pagination'
import type { PrintSettings } from '@core/model/types'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { selectedObject } from '../objects/state'
import { jobPage, pageRanges, printOf, rangeCount, renderPage, type PrintJobOptions } from '../print/printRender'
import { hydrationKey, useDocValue, useHydrated } from '../host/useDocValue'
import { nextPrintOptions, rememberedPrintOptions } from '../print/printOptions'
import { objectsOf, currentJob, exportPdf, printJob, renderContext } from '../print/printJob'
import '../styles/features.css'


type Scaling = 'none' | 'sheet' | 'cols' | 'rows' | 'custom'
function scalingOf(p: PrintSettings | undefined): Scaling {
  if (!isFitToPage(p)) return p?.scale && p.scale !== 100 ? 'custom' : 'none'
  const w = p?.fitToWidth ?? 0, h = p?.fitToHeight ?? 0
  return w === 1 && h === 1 ? 'sheet' : w === 1 && !h ? 'cols' : !w && h === 1 ? 'rows' : 'custom'
}
const SCALING: [Scaling, string, string][] = [
  ['none', 'No Scaling', 'Print sheets at their actual size'],
  ['sheet', 'Fit Sheet on One Page', 'Shrink the printout so that it fits on one page'],
  ['cols', 'Fit All Columns on One Page', 'Shrink the printout so that it is one page wide'],
  ['rows', 'Fit All Rows on One Page', 'Shrink the printout so that it is one page high'],
  ['custom', 'Custom Scaling…', 'Open Page Setup to set the scale']
]

export function PrintPage(): React.JSX.Element {
  const wb = useDoc((s) => s.workbook)
  const sheetId = useDoc((s) => s.activeSheetId)
  const version = useDoc((s) => s.version)
  const selection = useDoc((s) => s.selection)
  const [opts, setOpts] = useState(rememberedPrintOptions)
  const [page, setPage] = useState(0)
  const [busy, setBusy] = useState(false)
  const [actual, setActual] = useState(false)
  const stage = useRef<HTMLDivElement>(null)
  const [box, setBox] = useState({ w: 600, h: 700 })
  const sheet = wb.getSheet(sheetId) ?? wb.sheets[0]
  const print = printOf(sheet), chartPage = !!sheet.props.chartSheet, [chosen] = useState(() => selectedObject()?.kind === 'chart')

  const update = (patch: Partial<typeof opts>) => setOpts((o) => nextPrintOptions(o, patch))
  const job = useMemo(() => currentJob({ what: opts.what, ignorePrintArea: opts.ignorePrintArea }), [wb, version, sheetId, selection, opts.what, opts.ignorePrintArea]) // eslint-disable-line react-hooks/exhaustive-deps
  // Only the page on screen is built; the job itself is just bands and a count.
  const first = Math.max(1, opts.from ?? 1)
  const count = rangeCount(job, opts.from, opts.to)
  const inRange = { length: count }
  const index = Math.min(page, Math.max(0, count - 1))
  const current = useMemo(() => (count ? jobPage(job, first - 1 + index) : null), [job, first, index, count])
  // DocumentHost: the previewed page's cells are hydrated first (they may be far off screen).
  const previewRanges = useMemo(() => (current ? pageRanges(current) : []), [current])
  const hydrated = useHydrated(wb, current?.sheet.id, previewRanges, hydrationKey(wb, current?.sheet.id, previewRanges, version))
  const { value: objects, pending } = useDocValue(() => (current ? objectsOf(current) : undefined), [current, version], undefined)
  const html = useMemo(() => (current && hydrated && !pending ? renderPage(current, { ...renderContext(job.total), ...objects }) : ''), [current, job.total, version, hydrated, objects, pending]) // eslint-disable-line react-hooks/exhaustive-deps

  useLayoutEffect(() => {
    const el = stage.current
    if (!el) return
    const ro = new ResizeObserver(() => setBox({ w: el.clientWidth, h: el.clientHeight }))
    ro.observe(el)
    return () => ro.disconnect()
  }, [])
  useEffect(() => { if (page > 0 && page >= inRange.length) setPage(Math.max(0, inRange.length - 1)) }, [inRange.length, page])

  const paperW = current?.layout.paper.width ?? 816, paperH = current?.layout.paper.height ?? 1056
  const k = actual ? 1 : Math.max(0.1, Math.min((box.w - 36) / paperW, (box.h - 36) / paperH))
  const set = (patch: Partial<PrintSettings>) => printCmd.setPrintSettings(wb, sheet.id, patch)
  const preset = marginPresetOf(print)
  const scaling = scalingOf(print)
  const run = async (fn: () => Promise<unknown>) => {
    if (busy) return
    setBusy(true)
    try { await fn() } catch (e) { void useUi.getState().showMessage('Mythra Ledger', e instanceof Error ? e.message : String(e)) } finally { setBusy(false) }
  }
  const go = (n: number) => setPage(Math.max(0, Math.min(inRange.length - 1, n)))

  return (
    <div className="bs-page bs-print">
      <h1>Print</h1>
      <div className="print-layout">
        <div className="print-settings">
          <div className="print-top">
            <button type="button" className="bs-big primary" disabled={busy || !inRange.length} onClick={() => void run(() => printJob({ ...opts }))}><Printer size={26} /><span>Print</span></button>
            <label className="print-copies"><span>Copies</span><input type="number" min={1} max={999} value={opts.copies} onChange={(e) => update({ copies: Math.max(1, Math.min(999, Number(e.target.value) || 1)) })} /></label>
          </div>
          <button type="button" className="btn" disabled={busy || !inRange.length} onClick={() => void run(() => exportPdf({ ...opts }))}><FileDown size={14} /> Save as PDF…</button>
          <h3>Printer</h3>
          <div className="print-printer"><Printer size={20} /><span><strong>System print dialog</strong>Choose the printer and its properties when you print.</span></div>
          <h3>Settings</h3>
          <label className="print-field"><span>What to print</span>
            <select value={opts.what} onChange={(e) => { update({ what: e.target.value as PrintJobOptions['what'] }); setPage(0) }}>
              <option value="active">Print Active Sheets</option>
              <option value="workbook">Print Entire Workbook</option>
              <option value="selection">{chosen && !chartPage ? 'Print Selected Chart' : 'Print Selection'}</option>
            </select>
          </label>
          <label className="print-check"><input type="checkbox" checked={!!opts.ignorePrintArea} disabled={opts.what === 'selection'} onChange={(e) => update({ ignorePrintArea: e.target.checked })} /> Ignore Print Area</label>
          <div className="print-field"><span>Pages</span>
            <div className="print-range">
              <input type="number" min={1} aria-label="First page" placeholder="1" value={opts.from ?? ''} onChange={(e) => { update({ from: e.target.value ? Math.max(1, Number(e.target.value)) : undefined }); setPage(0) }} />
              to
              <input type="number" min={1} aria-label="Last page" placeholder={String(job.total || 1)} value={opts.to ?? ''} onChange={(e) => { update({ to: e.target.value ? Math.max(1, Number(e.target.value)) : undefined }); setPage(0) }} />
            </div>
          </div>
          <label className="print-field"><span>Orientation</span>
            <select value={print?.orientation ?? 'portrait'} onChange={(e) => set({ orientation: e.target.value === 'landscape' ? 'landscape' : chartPage ? 'portrait' : undefined })}>
              <option value="portrait">Portrait Orientation</option>
              <option value="landscape">Landscape Orientation</option>
            </select>
          </label>
          <label className="print-field"><span>Paper size</span>
            <select value={String(paperOf(print).code)} onChange={(e) => set({ paperSize: e.target.value })}>
              {PAPERS.map((p) => <option key={p.code} value={p.code}>{p.name} — {p.detail}</option>)}
            </select>
          </label>
          <label className="print-field"><span>Margins</span>
            <select value={preset} onChange={(e) => {
              const v = e.target.value
              if (v === 'custom') useUi.getState().openDialog({ type: 'pageSetup', tab: 'margins' })
              else set({ margins: { ...MARGIN_PRESETS.find((m) => m.id === v)!.margins } })
            }}>
              {MARGIN_PRESETS.map((m) => <option key={m.id} value={m.id}>{m.label} Margins</option>)}
              <option value="custom">{preset === 'custom' ? 'Custom Margins' : 'Custom Margins…'}</option>
            </select>
          </label>
          <label className="print-field"><span>Scaling</span>
            <select value={chartPage ? 'none' : scaling} disabled={chartPage} title={SCALING.find((s) => s[0] === scaling)?.[2]} onChange={(e) => {
              const v = e.target.value as Scaling
              if (v === 'none') set({ scale: undefined, fitToWidth: undefined, fitToHeight: undefined })
              else if (v === 'sheet') set({ scale: undefined, fitToWidth: 1, fitToHeight: 1 })
              else if (v === 'cols') set({ scale: undefined, fitToWidth: 1, fitToHeight: 0 })
              else if (v === 'rows') set({ scale: undefined, fitToWidth: 0, fitToHeight: 1 })
              else useUi.getState().openDialog({ type: 'pageSetup', tab: 'page' })
            }}>
              {SCALING.map(([id, label]) => <option key={id} value={id}>{id === 'custom' && scaling === 'custom' ? `Custom (${Math.round((current?.layout.scale ?? 1) * 100)}%)` : label}</option>)}
            </select>
          </label>
          <button type="button" className="print-link" onClick={() => useUi.getState().openDialog({ type: 'pageSetup' })}>Page Setup</button>
        </div>
        <div className="print-preview" aria-label="Print preview">
          <div className="print-stage" ref={stage}>
            {current ? (
              <div className="print-paper" key={`${index}-${current.sheet.id}`} data-state="open" style={{ width: paperW * k, height: paperH * k }}>
                <div style={{ width: paperW, height: paperH, transform: `scale(${k})`, transformOrigin: '0 0' }} dangerouslySetInnerHTML={{ __html: html }} />
              </div>
            ) : <p className="print-empty">We didn't find anything to print.</p>}
          </div>
          <div className="print-nav">
            <button type="button" className="icon-btn" aria-label="Previous page" title="Previous page" disabled={index <= 0} onClick={() => go(index - 1)}><ChevronLeft size={16} /></button>
            <input aria-label="Current page" value={inRange.length ? index + 1 : 0} onChange={(e) => { const n = Number(e.target.value); if (Number.isFinite(n) && n >= 1) go(n - 1) }} />
            <span>of {inRange.length}</span>
            <button type="button" className="icon-btn" aria-label="Next page" title="Next page" disabled={index >= inRange.length - 1} onClick={() => go(index + 1)}><ChevronRight size={16} /></button>
            <span className="flex" />
            {current && <span className="ps-hint">{current.sheet.name} · {paperOf(current.sheet.props.print).name} · {Math.round(current.layout.scale * 100)}%</span>}
            <button type="button" className={`icon-btn ${actual ? 'active' : ''}`} aria-pressed={actual} title={actual ? 'Zoom to Page' : 'Actual size'} aria-label="Zoom to Page" onClick={() => setActual((v) => !v)}>{actual ? <Minimize2 size={14} /> : <Maximize2 size={14} />}</button>
          </div>
        </div>
      </div>
    </div>
  )
}
