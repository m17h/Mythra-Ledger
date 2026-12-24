/**
 * Print / Save as PDF: mounts the rendered pages in a print-only root (styles/features.css hides
 * the app under @media print), adds one named CSS @page per paper size, then asks the main process
 * to open the system print dialog or write a PDF. The root is removed afterwards.
 *
 * Big jobs: the page range is applied before anything is built, jobs over CONFIRM_PAGES ask first,
 * jobs over MAX_PAGES are refused with an explanation, and pages are built in small batches that
 * yield to the UI (with progress in the status bar), so Escape/Cancel can stop a long build.
 */
import { useDoc } from '../state/doc'
import { countText } from '@core/format'
import { useComments } from '../comments/state'
import { useUi } from '../state/ui'
import type { ChartData } from '@core/charts/data'
import { cellPictures } from '@core/commands'
import { hasLive, type LiveData } from '@core/shapes/live'
import type { CellsPicture } from '@core/shapes/render'
import { cellsPicture } from './cellsPicture'
import { selectedObject } from '../objects/state'
import { buildJob, jobPage, pageCharts, pageRanges, pageSizes, printOf, rangeCount, renderPage, type JobPage, type PrintJob, type PrintJobOptions } from './printRender'
import { hostFor } from '../host/current'
import { after, docCall, docQuery, isPromise, withRanges, type Maybe } from '../host/route'
import { untitledName } from '../recovery/autorecover'
import { paperOf } from '@core/print/paper'
import { confirmPlain } from '../files/lock'
import '../styles/features.css'

interface PrintBridge {
  print(job: { pageSize?: string | { width: number; height: number }; landscape?: boolean; copies?: number }): Promise<boolean>
  pdf(options: { suggestedName?: string; openAfter?: boolean }): Promise<string | null>
}
const bridge = (): PrintBridge | undefined => (window as unknown as { api?: { print?: PrintBridge } }).api?.print

/** Ask before building more pages than this. */
export const CONFIRM_PAGES = 300
/** Never build more pages than this in one job (memory). */
export const MAX_PAGES = 3000

export function fileNameOf(path: string | null): string {
  return path ? path.split(/[\\/]/).at(-1) ?? path : 'Book1'
}

export function renderContext(total: number): { wb: ReturnType<typeof useDoc.getState>['workbook']; fileName: string; filePath: string | null; total: number; version: number; allNotes: boolean } {
  const st = useDoc.getState()
  return { wb: st.workbook, fileName: st.filePath ? fileNameOf(st.filePath) : (untitledName(st.workbook) ?? 'Book1'), filePath: st.filePath, total, version: st.version, allNotes: useComments.getState().allNotes }
}

export function currentJob(o: PrintJobOptions): PrintJob {
  const st = useDoc.getState(), opts = { ...o, allNotes: useComments.getState().allNotes }
  const chart = opts.what === 'selection' ? selectedObject() : null
  return buildJob(st.workbook, st.activeSheetId, st.selection.ranges, chart?.kind === 'chart' ? { ...opts, chartId: chart.id } : opts)
}

/** What the objects of a page show, by chart id, sheet id and reference. */
export interface PageData { charts?: Map<string, ChartData>; live?: Map<string, LiveData>; cells: Map<string, CellsPicture>; /** The pictures in cells are in this window. */ pictures?: true }
export const pageData = (): PageData => ({ cells: new Map() })

/**
 * Read what the charts, linked texts and linked pictures of a page show, which may come from any
 * sheet: from the DocumentHost when it runs. `known` is filled and handed back.
 */
export function objectsOf(p: JobPage, known: PageData = pageData()): Maybe<PageData> {
  const { workbook: wb, version } = useDoc.getState(), work: (() => Maybe<unknown>)[] = [], { sheet } = p
  if (hostFor(wb)) {
    const charts = (known.charts ??= new Map()), live = (known.live ??= new Map())
    for (const chart of pageCharts(p)) if (!charts.has(chart.id)) work.push(() => after(docQuery<ChartData>('chartData', { sheetId: sheet.id, chart }), (d) => charts.set(chart.id, d)))
    if (hasLive(sheet) && !live.has(sheet.id)) work.push(() => after(docQuery<LiveData>('objectData', { sheetId: sheet.id }), (d) => live.set(sheet.id, d)))
  }
  if (!p.chart && !p.notes) for (const im of sheet.props.images) if (im.source && !known.cells.has(im.source)) work.push(() => after(cellsPicture(wb, sheet, im.source!, version), (c) => { if (c) known.cells.set(im.source!, c) }))
  if (hostFor(wb) && !known.pictures) work.push(() => after(docCall(wb, 'cmd', 'cellPictures', cellPictures, [null, [...wb.online.pictures.keys()]], true), (list) => { for (const [src, data] of list) wb.online.pictures.set(src, data); known.pictures = true }))
  let done: Maybe<unknown> = undefined
  for (const w of work) done = after(done, w)
  return after(done, () => known)
}

const NAMED: Record<number, string> = { 1: 'Letter', 5: 'Legal', 3: 'Tabloid', 8: 'A3', 9: 'A4', 11: 'A5' }

function pageCss(pages: JobPage[]): string {
  const sizes = pageSizes(pages)
  const first = sizes[0]
  const rules = sizes.map((s) => `@page p${s.key} { size: ${s.width}in ${s.height}in; margin: 0; }\n#cellar-print-root .pp-page[data-paper="${s.key}"] { page: p${s.key}; }`)
  return `@page { size: ${first?.width ?? 8.5}in ${first?.height ?? 11}in; margin: 0; }\n${rules.join('\n')}`
}

/** Raised when the user cancels a long build. */
export class PrintCancelled extends Error { constructor() { super('Cancelled') } }

let cancelRequested = false
/** Stop the page build in progress (Escape while "Preparing pages…" shows). */
export function cancelPrintBuild(): void { cancelRequested = true }

/** Decide whether a job of `count` pages may be built. Pure; exported for tests. */
export function checkJobSize(count: number): 'empty' | 'ok' | 'confirm' | 'tooBig' {
  if (count <= 0) return 'empty'
  if (count > MAX_PAGES) return 'tooBig'
  return count > CONFIRM_PAGES ? 'confirm' : 'ok'
}

/** Build the HTML for pages [from, to] (1-based) in batches that yield to the UI. */
export async function buildPages(job: PrintJob, from: number, to: number, onProgress?: (done: number, total: number) => void): Promise<{ pages: JobPage[]; html: string }> {
  const rc = renderContext(job.total)
  const pages: JobPage[] = [], html: string[] = [], known = pageData()
  const count = to - from + 1
  for (let i = from - 1; i < to; i++) {
    if (cancelRequested) throw new PrintCancelled()
    const p = jobPage(job, i)
    if (!p) break
    pages.push(p)
    // DocumentHost: the page's cells are hydrated into the replica just for this render.
    const page: Maybe<string> = after(objectsOf(p, known), (data) => withRanges(rc.wb, p.sheet.id, pageRanges(p), () => renderPage(p, { ...rc, ...data }))) as Maybe<string>
    html.push(isPromise(page) ? await page : page)
    if (pages.length % 20 === 0) {
      onProgress?.(pages.length, count)
      await new Promise((r) => setTimeout(r, 0))
    }
  }
  return { pages, html: html.join('') }
}

async function withPrintRoot<T>(opts: PrintJobOptions, work: (first: JobPage) => Promise<T>): Promise<T | null> {
  const ui = useUi.getState()
  const job = currentJob(opts)
  const from = Math.max(1, opts.from ?? 1), to = Math.min(job.total, opts.to ?? job.total)
  const count = rangeCount(job, from, to)
  const size = checkJobSize(count)
  if (size === 'empty') { await ui.showMessage('Mythra Ledger', "We didn't find anything to print."); return null }
  if (size === 'tooBig') {
    await ui.showMessage('Mythra Ledger', `This would print ${countText(count)} pages. Mythra Ledger prints up to ${countText(MAX_PAGES)} pages at a time.\n\nSet a print area (Page Layout › Print Area), choose a page range in File › Print, or use Fit to pages.`)
    return null
  }
  if (size === 'confirm' && (await ui.showMessage('Mythra Ledger', `This will print ${countText(count)} pages. Do you want to continue?`, ['Print', 'Cancel'])) !== 'Print') return null
  cancelRequested = false
  const onKey = (e: KeyboardEvent) => { if (e.key === 'Escape') cancelPrintBuild() }
  window.addEventListener('keydown', onKey, true)
  const style = document.createElement('style')
  const root = document.createElement('div')
  try {
    const built = await buildPages(job, from, to, (done, total) => ui.set({ status: `Preparing pages… ${done} of ${total} (Esc to cancel)` }))
    style.id = 'cellar-print-css'
    style.textContent = pageCss(built.pages)
    root.id = 'cellar-print-root'
    root.setAttribute('aria-hidden', 'true')
    root.innerHTML = built.html
    document.head.appendChild(style)
    document.body.appendChild(root)
    await document.fonts?.ready
    await Promise.all(Array.from(root.querySelectorAll('img')).map((img) => img.decode().catch(() => {})))
    await new Promise((r) => requestAnimationFrame(() => r(null)))
    useUi.getState().set({ status: null })
    return await work(built.pages[0])
  } catch (e) {
    if (e instanceof PrintCancelled) return null
    throw e
  } finally {
    window.removeEventListener('keydown', onKey, true)
    if (useUi.getState().status?.startsWith('Preparing pages')) useUi.getState().set({ status: null })
    root.remove()
    style.remove()
  }
}

function driverPage(p: JobPage | undefined): { pageSize?: string | { width: number; height: number }; landscape: boolean } {
  if (!p) return { landscape: false }
  const print = printOf(p.sheet)
  const landscape = print.orientation === 'landscape'
  const named = NAMED[paperOf(print).code]
  if (named) return { pageSize: named, landscape }
  const w = (landscape ? p.layout.paper.height : p.layout.paper.width) / 96 * 25400
  const h = (landscape ? p.layout.paper.width : p.layout.paper.height) / 96 * 25400
  return { pageSize: { width: w, height: h }, landscape }
}

/** Print the job's pages through the system print dialog. */
export async function printJob(opts: PrintJobOptions & { copies?: number }): Promise<boolean> {
  const api = bridge()
  const r = await withPrintRoot(opts, async (first) => {
    if (!api) { window.print(); return true }
    return api.print({ ...driverPage(first), copies: opts.copies })
  })
  return r === true
}

/** Save the job's pages as a PDF via a save dialog. Resolves the path, or null when cancelled. */
export async function exportPdf(opts: PrintJobOptions = { what: 'active' }, openAfter = false): Promise<string | null> {
  const api = bridge()
  if (!api) return null
  const st = useDoc.getState()
  if (!await confirmPlain(st.workbook, 'A PDF file')) return null
  const suggested = st.filePath ? fileNameOf(st.filePath) : (untitledName(st.workbook) ?? 'Book1')
  return (await withPrintRoot(opts, () => api.pdf({ suggestedName: suggested, openAfter }))) ?? null
}
