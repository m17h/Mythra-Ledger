/** The button at the corner of a selection with data (Ctrl+Q): formats, charts, totals, tables and sparklines for it. */
import { boxNumber, storedValue } from '@core/commands/boxText'
import { useEffect, useLayoutEffect, useRef, useState, useSyncExternalStore } from 'react'
import { create } from 'zustand'
import {
  ArrowDownRight, ChartArea, ChartColumn, ChartColumnBig, ChartColumnStacked, ChartLine, ChartNoAxesColumn, ChartPie, ChartScatter, Copy, Ellipsis, Eraser, Fingerprint, GitCommitHorizontal,
  Hash, Percent, Rows3, Sigma, SquareArrowUpRight, Table, Table2, TextSearch, TrendingUp, Zap, type LucideIcon
} from 'lucide-react'
import { DEFAULT_CHART_H, DEFAULT_CHART_W } from '@core/charts/fromRange'
import * as core from '@core/commands'
import type { RangeAddress } from '@core/model/address'
import type { ChartDef, ChartType } from '@core/model/types'
import { errorText } from '../audit/parts'
import { run } from '../commands/registry'
import { focusGrid, gridCtl, subscribeViewport, viewportTick } from '../grid/controller'
import { fillHandleRect } from '../grid/overlay'
import { Exit } from '../motion/Exit'
import { chartBeforehand } from '../objects/objectActions'
import { ChartView } from '../objects/LazyChartView'
import { useDoc } from '../state/doc'
import { useSettings } from '../state/settings'
import { useUi } from '../state/ui'
import { call } from './parts'

type Target = { sheetId: string; range: RangeAddress; info: core.QuickInfo }
export const useQuick = create<{ open: Target | null; at: { x: number; y: number } }>(() => ({ open: null, at: { x: 0, y: 0 } }))

const say = (e: unknown) => void useUi.getState().showMessage('Mythra Ledger', errorText(e))
const lastRange = () => { const s = useDoc.getState().selection; return s.ranges[s.ranges.length - 1] }
/** Where the button goes: the corner of the selection, or what is on screen of it. */
function corner(range: RangeAddress): { x: number; y: number } | null {
  const vp = gridCtl.current?.viewport()
  const h = vp && fillHandleRect(vp, { active: range.start, ranges: [range] })
  return h && h.x < vp.width - 34 && h.y < vp.height - 26 ? { x: h.x + h.w + 3, y: h.y + h.h + 3 } : null
}

/** Ctrl+Q: opens for the selection; a single cell stands for the data around it. */
export async function openQuickAnalysis(): Promise<void> {
  const doc = useDoc.getState(), sheetId = doc.activeSheetId
  let range = lastRange()
  if (range.start.row === range.end.row && range.start.col === range.end.col) {
    const around = await call('quickRegion', core.quickRegion, [sheetId, range.start], true)
    if (around) { range = around; doc.setSelection({ active: doc.selection.active, ranges: [around] }) }
  }
  const info = await call('quickInfo', core.quickInfo, [sheetId, range], true)
  if (!info) return say(new Error('Select cells with data to analyze.'))
  const box = document.querySelector('.grid-a11y-row')?.parentElement?.getBoundingClientRect()
  const c = corner(range)
  useQuick.setState({ open: { sheetId, range, info }, at: { x: (box?.left ?? 0) + (c?.x ?? 200), y: (box?.top ?? 0) + (c ? c.y + 24 : 120) } })
}
export const closeQuick = (): void => { stopLook(); useQuick.setState({ open: null }) }

/** What the panel shows on the sheet for a look. It is no change of the document (Workbook.tryOut). */
let looking: { wb: unknown; is: Promise<unknown> } | null = null
export function lookAt(t: Target, look: core.QuickLook): void {
  looking = { wb: useDoc.getState().workbook, is: call('quickLook', core.quickLook, [t.sheetId, t.range, look]).catch(() => false) }
}
export function stopLook(): void {
  const was = looking
  looking = null
  if (was && was.wb === useDoc.getState().workbook) void call('endQuickLook', core.endQuickLook, []).catch(() => {})
}

/** Over the grid: the button. */
export function QuickAnalysisButton(): React.JSX.Element | null {
  useSyncExternalStore(subscribeViewport, viewportTick)
  const selection = useDoc((s) => s.selection), sheetId = useDoc((s) => s.activeSheetId), version = useDoc((s) => s.version)
  const on = useSettings((s) => s.showQuickAnalysis), opened = useQuick((s) => !!s.open), busy = useUi((s) => !!s.editing || !!s.lastFill || !!s.clip || !!s.dialog)
  const [ready, setReady] = useState<{ sheetId: string; range: RangeAddress } | null>(null)
  const range = selection.ranges[selection.ranges.length - 1], single = range.start.row === range.end.row && range.start.col === range.end.col
  const want = on && !busy && !opened && !single && selection.ranges.length === 1
  useEffect(() => {
    setReady(null)
    if (!want) return
    let live = true
    // Not while the selection is still being dragged.
    const t = window.setTimeout(() => { call('quickInfo', core.quickInfo, [sheetId, range], true).then((q) => { if (live && q) setReady({ sheetId, range }) }, () => {}) }, 350)
    return () => { live = false; window.clearTimeout(t) }
  }, [selection, sheetId, version, want])
  const at = ready && want && ready.sheetId === sheetId && ready.range === range ? corner(range) : null
  return <Exit>{at && <button className="autofill-options qa-button" style={{ left: at.x, top: at.y }} data-motion="fade" data-state="open" title="Quick Analysis (Ctrl+Q)" aria-label="Quick Analysis" onMouseDown={(e) => e.preventDefault()} onClick={() => run('data.quickAnalysis')}><Zap size={13} /></button>}</Exit>
}

interface Item { label: string; icon: LucideIcon; title?: string; ask?: string; act: (value?: string) => unknown; look?: (value?: string) => core.QuickLook; chart?: { type?: ChartType; stacked?: ChartDef['stacked'] } }
const TABS = ['Formatting', 'Charts', 'Totals', 'Tables', 'Sparklines'] as const

function itemsOf(tab: (typeof TABS)[number], t: Target): Item[] {
  const { sheetId, range, info } = t
  const format = (kind: core.QuickFormat): Pick<Item, 'act' | 'look'> => {
    const value = (v?: string) => (kind === 'greaterThan' ? storedValue(v ?? boxNumber(info.middle)).replace(/^=/, '') : v)
    return { act: (v) => call('quickFormat', core.quickFormat, [sheetId, range, kind, value(v)]), look: (v) => ({ show: 'format', kind, value: value(v) }) }
  }
  const total = (kind: core.QuickTotal, where: 'below' | 'right'): Pick<Item, 'act' | 'look'> => ({ act: () => call('quickTotals', core.quickTotals, [sheetId, range, kind, where]), look: () => ({ show: 'totals', kind, where }) })
  const chart = (type: ChartType, stacked?: ChartDef['stacked']): Pick<Item, 'act' | 'chart'> => ({ act: () => run('insert.chartType', { type, stacked }), chart: { type, stacked } })
  switch (tab) {
    case 'Formatting': return info.numeric ? [
      { label: 'Data Bars', icon: Rows3, ...format('dataBar') }, { label: 'Color Scale', icon: ChartNoAxesColumn, ...format('colorScale') }, { label: 'Icon Set', icon: ArrowDownRight, ...format('iconSet') },
      { label: 'Greater Than', icon: SquareArrowUpRight, ask: 'Format cells greater than:', ...format('greaterThan') }, { label: 'Top 10%', icon: Percent, ...format('top10') }, { label: 'Clear Format', icon: Eraser, title: 'Remove conditional formatting', ...format('clear') }
    ] : [
      { label: 'Text Contains', icon: TextSearch, ask: 'Format cells that contain the text:', ...format('containsText') }, { label: 'Duplicate Values', icon: Copy, ...format('duplicate') }, { label: 'Unique Values', icon: Fingerprint, ...format('unique') },
      { label: 'Clear Format', icon: Eraser, title: 'Remove conditional formatting', ...format('clear') }
    ]
    case 'Charts': return info.numeric ? [
      { label: 'Recommended', icon: ChartColumn, act: () => run('insert.recommendedChart'), chart: {} }, { label: 'Clustered Column', icon: ChartColumnBig, ...chart('column', 'none') }, { label: 'Stacked Column', icon: ChartColumnStacked, ...chart('column', 'stacked') },
      { label: 'Line', icon: ChartLine, ...chart('line', 'none') }, { label: 'Pie', icon: ChartPie, ...chart('pie') }, { label: 'Area', icon: ChartArea, ...chart('area', 'none') }, { label: 'Scatter', icon: ChartScatter, ...chart('scatter') }, { label: 'More…', icon: Ellipsis, act: () => run('insert.chart') }
    ] : []
    case 'Totals': return info.numeric ? [
      { label: 'Sum', icon: Sigma, title: 'Sum in the row below', ...total('sum', 'below') }, { label: 'Average', icon: ChartNoAxesColumn, title: 'Average in the row below', ...total('average', 'below') }, { label: 'Count', icon: Hash, title: 'Count in the row below', ...total('count', 'below') },
      { label: '% Total', icon: Percent, title: 'Share of the total, in the row below', ...total('percent', 'below') }, { label: 'Running Total', icon: TrendingUp, title: 'Running total in the row below', ...total('running', 'below') },
      { label: 'Sum →', icon: Sigma, title: 'Sum in the column to the right', ...total('sum', 'right') }, { label: 'Average →', icon: ChartNoAxesColumn, title: 'Average in the column to the right', ...total('average', 'right') }, { label: 'Count →', icon: Hash, title: 'Count in the column to the right', ...total('count', 'right') },
      { label: '% Total →', icon: Percent, title: 'Share of the total, in the column to the right', ...total('percent', 'right') }, { label: 'Running →', icon: TrendingUp, title: 'Running total in the column to the right', ...total('running', 'right') }
    ] : []
    case 'Tables': return [{ label: 'Table', icon: Table, act: () => run('insert.table'), look: () => ({ show: 'table' }) }, { label: 'PivotTable', icon: Table2, act: () => run('insert.pivotTable') }]
    default: return info.numeric ? (['line', 'column', 'winLoss'] as const).map((k) => ({ label: { line: 'Line', column: 'Column', winLoss: 'Win/Loss' }[k], icon: { line: TrendingUp, column: ChartColumn, winLoss: GitCommitHorizontal }[k], title: 'A small chart per row, in the column to the right', act: () => call('quickSparklines', core.quickSparklines, [sheetId, range, k]), look: () => ({ show: 'sparklines' as const, type: k }) })) : []
  }
}

const HINTS: Record<(typeof TABS)[number], string> = {
  Formatting: 'Conditional formatting highlights interesting data.', Charts: 'Charts help you see the data.', Totals: 'Formulas calculate totals below the data or, with an arrow, to its right.',
  Tables: 'Tables sort, filter and summarize data.', Sparklines: 'Sparklines are small charts inside cells.'
}

/** The panel itself, outside the grid so that nothing cuts it off. */
export function QuickAnalysisPanel(): React.JSX.Element | null {
  const open = useQuick((s) => s.open), at = useQuick((s) => s.at)
  return <Exit>{open && <Panel key={`${open.sheetId}${JSON.stringify(open.range)}`} target={open} at={at} data-motion="pop" data-state="open" />}</Exit>
}

function Panel({ target, at, ...motion }: { target: Target; at: { x: number; y: number }; 'data-motion'?: string; 'data-state'?: string; inert?: boolean }): React.JSX.Element {
  const wb = useDoc((x) => x.workbook), version = useDoc((x) => x.version)
  const [tab, setTab] = useState<(typeof TABS)[number]>('Formatting'), [ask, setAsk] = useState<Item | null>(null), [value, setValue] = useState('')
  const box = useRef<HTMLDivElement>(null), items = itemsOf(tab, target), [chart, setChart] = useState<ChartDef | null>(null)
  // Pointing at a choice, or going to it with the keys, shows what it does; a moment later, so that passing over it does not.
  const timer = useRef(0), shown = useRef<string | null>(null)
  const look = (i: Item | null, v?: string) => {
    window.clearTimeout(timer.current)
    if (!i || (!i.look && !i.chart)) { shown.current = null; setChart(null); stopLook(); return }
    const key = `${i.label}|${v ?? ''}`
    if (shown.current === key) return
    timer.current = window.setTimeout(() => {
      shown.current = key
      if (i.look) { setChart(null); lookAt(target, i.look(v)); return }
      stopLook()
      void chartBeforehand(i.chart!).then((c) => { if (shown.current === key) setChart(c?.series.length ? c : null) }, () => {})
    }, 150)
  }
  useEffect(() => () => { window.clearTimeout(timer.current); shown.current = null; stopLook() }, [])
  const [pos, setPos] = useState({ left: at.x, top: at.y })
  useLayoutEffect(() => { const b = box.current?.getBoundingClientRect(); if (b) setPos({ left: Math.max(8, Math.min(at.x, window.innerWidth - b.width - 8)), top: Math.max(8, Math.min(at.y, window.innerHeight - b.height - 8)) }) }, [at, tab])
  useEffect(() => { box.current?.querySelector<HTMLElement>('[role=tab][aria-selected=true]')?.focus() }, [])
  useEffect(() => {
    const out = (e: PointerEvent) => { if (!box.current?.contains(e.target as Node)) closeQuick() }
    window.addEventListener('pointerdown', out, true)
    return () => window.removeEventListener('pointerdown', out, true)
  }, [])
  const act = (i: Item, v?: string) => {
    window.clearTimeout(timer.current)
    shown.current = null
    closeQuick()
    focusGrid()
    try { void Promise.resolve(i.act(v)).catch(say) } catch (e) { say(e) }
  }
  const choose = (i: Item) => {
    if (!i.ask) return act(i)
    const first = target.info.numeric ? boxNumber(target.info.middle) : ''
    setAsk(i)
    setValue(first)
    look(first ? i : null, first)
  }
  const step = (e: React.KeyboardEvent, all: HTMLElement[]) => {
    const d = e.key === 'ArrowRight' ? 1 : e.key === 'ArrowLeft' ? -1 : 0
    if (!d || !all.length) return false
    e.preventDefault()
    const next = all[(all.indexOf(document.activeElement as HTMLElement) + d + all.length) % all.length]
    next.focus()
    if (next.getAttribute('role') === 'tab') next.click()
    return true
  }
  return (
    <div ref={box} {...motion} className="qa-panel" role="dialog" aria-label="Quick Analysis" style={pos}
      onKeyDown={(e) => {
        e.stopPropagation()
        if (e.key === 'Escape') { e.preventDefault(); look(null); if (ask) setAsk(null); else { closeQuick(); focusGrid() } return }
        const el = e.target as HTMLElement, all = (s: string) => [...(box.current?.querySelectorAll<HTMLElement>(s) ?? [])]
        if (el.getAttribute('role') === 'tab') { if (!step(e, all('[role=tab]')) && e.key === 'ArrowDown') { e.preventDefault(); all('.qa-item')[0]?.focus() } }
        else if (el.classList.contains('qa-item') && !step(e, all('.qa-item')) && e.key === 'ArrowUp') { e.preventDefault(); all('[aria-selected=true]')[0]?.focus() }
      }}>
      <div className="tabs-row" role="tablist">{TABS.map((x) => <button key={x} role="tab" aria-selected={x === tab} tabIndex={x === tab ? 0 : -1} className={`tab ${x === tab ? 'active' : ''}`} onClick={() => { look(null); setTab(x); setAsk(null) }}>{x}</button>)}</div>
      {ask ? (
        <form className="qa-ask" onSubmit={(e) => { e.preventDefault(); act(ask, value) }}>
          <label htmlFor="qa-value">{ask.ask}</label><input id="qa-value" autoFocus value={value} onFocus={(e) => e.currentTarget.select()} onChange={(e) => { setValue(e.target.value); look(e.target.value.trim() ? ask : null, e.target.value) }} />
          <button className="btn primary" disabled={!value.trim()}>OK</button>
        </form>
      ) : (
        <div className="qa-items" onPointerLeave={() => look(null)} onBlur={(e) => { if (!e.currentTarget.contains(e.relatedTarget)) look(null) }}>
          {items.length ? items.map((i) => <button key={i.label} className="qa-item" title={i.title ?? i.label} onPointerEnter={() => look(i)} onFocus={() => look(i)} onClick={() => choose(i)}><i.icon size={20} strokeWidth={1.6} />{i.label}</button>) : <p className="muted" style={{ margin: 8 }}>The selection has no numbers for this.</p>}
        </div>
      )}
      <p className="qa-hint">{HINTS[tab]}</p>
      {chart && <div className={`qa-chart objects-colors${pos.top < 236 ? ' under' : ''}`} aria-hidden="true"><ChartView wb={wb} sheetId={target.sheetId} chart={chart} width={DEFAULT_CHART_W} height={DEFAULT_CHART_H} pxWidth={360} pxHeight={Math.round((360 * DEFAULT_CHART_H) / DEFAULT_CHART_W)} version={version} /></div>}
    </div>
  )
}
