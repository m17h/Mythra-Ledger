/** The button at the corner of a selection with data (Ctrl+Q): formats, charts, totals, tables and sparklines for it. */
import { boxNumber, storedValue } from '@core/commands/boxText'
import { useEffect, useLayoutEffect, useRef, useState, useSyncExternalStore } from 'react'
import { create } from 'zustand'
import {
  ArrowDownRight, ChartArea, ChartColumn, ChartColumnBig, ChartColumnStacked, ChartLine, ChartNoAxesColumn, ChartPie, ChartScatter, Copy, Ellipsis, Eraser, Fingerprint, GitCommitHorizontal,
  Hash, Percent, Rows3, Sigma, SquareArrowUpRight, Table, Table2, TextSearch, TrendingUp, Zap, type LucideIcon
} from 'lucide-react'
import * as core from '@core/commands'
import type { RangeAddress } from '@core/model/address'
import { errorText } from '../audit/parts'
import { run } from '../commands/registry'
import { focusGrid, gridCtl, subscribeViewport, viewportTick } from '../grid/controller'
import { fillHandleRect } from '../grid/overlay'
import { Exit } from '../motion/Exit'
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
export const closeQuick = (): void => { useQuick.setState({ open: null }) }

/** Over the grid: the button. */
export function QuickAnalysisButton(): React.JSX.Element | null {
  useSyncExternalStore(subscribeViewport, viewportTick)
  const selection = useDoc((s) => s.selection), sheetId = useDoc((s) => s.activeSheetId), version = useDoc((s) => s.version)
  const on = useSettings((s) => s.showQuickAnalysis), busy = useUi((s) => !!s.editing || !!s.lastFill || !!s.clip || !!s.dialog)
  const [ready, setReady] = useState<{ sheetId: string; range: RangeAddress } | null>(null)
  const range = selection.ranges[selection.ranges.length - 1], single = range.start.row === range.end.row && range.start.col === range.end.col
  const want = on && !busy && !single && selection.ranges.length === 1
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

interface Item { label: string; icon: LucideIcon; title?: string; ask?: string; act: (value?: string) => unknown }
const TABS = ['Formatting', 'Charts', 'Totals', 'Tables', 'Sparklines'] as const

function itemsOf(tab: (typeof TABS)[number], t: Target): Item[] {
  const { sheetId, range, info } = t
  const format = (kind: core.QuickFormat) => (v?: string) => call('quickFormat', core.quickFormat, [sheetId, range, kind, kind === 'greaterThan' ? storedValue(v ?? '').replace(/^=/, '') : v])
  const total = (kind: core.QuickTotal, where: 'below' | 'right') => () => call('quickTotals', core.quickTotals, [sheetId, range, kind, where])
  const chart = (type: string, stacked?: string) => () => run('insert.chartType', { type, stacked })
  switch (tab) {
    case 'Formatting': return info.numeric ? [
      { label: 'Data Bars', icon: Rows3, act: format('dataBar') }, { label: 'Color Scale', icon: ChartNoAxesColumn, act: format('colorScale') }, { label: 'Icon Set', icon: ArrowDownRight, act: format('iconSet') },
      { label: 'Greater Than', icon: SquareArrowUpRight, ask: 'Format cells greater than:', act: format('greaterThan') }, { label: 'Top 10%', icon: Percent, act: format('top10') }, { label: 'Clear Format', icon: Eraser, title: 'Remove conditional formatting', act: format('clear') }
    ] : [
      { label: 'Text Contains', icon: TextSearch, ask: 'Format cells that contain the text:', act: format('containsText') }, { label: 'Duplicate Values', icon: Copy, act: format('duplicate') }, { label: 'Unique Values', icon: Fingerprint, act: format('unique') },
      { label: 'Clear Format', icon: Eraser, title: 'Remove conditional formatting', act: format('clear') }
    ]
    case 'Charts': return info.numeric ? [
      { label: 'Recommended', icon: ChartColumn, act: () => run('insert.recommendedChart') }, { label: 'Clustered Column', icon: ChartColumnBig, act: chart('column', 'none') }, { label: 'Stacked Column', icon: ChartColumnStacked, act: chart('column', 'stacked') },
      { label: 'Line', icon: ChartLine, act: chart('line', 'none') }, { label: 'Pie', icon: ChartPie, act: chart('pie') }, { label: 'Area', icon: ChartArea, act: chart('area', 'none') }, { label: 'Scatter', icon: ChartScatter, act: chart('scatter') }, { label: 'More…', icon: Ellipsis, act: () => run('insert.chart') }
    ] : []
    case 'Totals': return info.numeric ? [
      { label: 'Sum', icon: Sigma, title: 'Sum in the row below', act: total('sum', 'below') }, { label: 'Average', icon: ChartNoAxesColumn, title: 'Average in the row below', act: total('average', 'below') }, { label: 'Count', icon: Hash, title: 'Count in the row below', act: total('count', 'below') },
      { label: '% Total', icon: Percent, title: 'Share of the total, in the row below', act: total('percent', 'below') }, { label: 'Running Total', icon: TrendingUp, title: 'Running total in the row below', act: total('running', 'below') },
      { label: 'Sum →', icon: Sigma, title: 'Sum in the column to the right', act: total('sum', 'right') }, { label: 'Average →', icon: ChartNoAxesColumn, title: 'Average in the column to the right', act: total('average', 'right') }, { label: 'Count →', icon: Hash, title: 'Count in the column to the right', act: total('count', 'right') },
      { label: '% Total →', icon: Percent, title: 'Share of the total, in the column to the right', act: total('percent', 'right') }, { label: 'Running →', icon: TrendingUp, title: 'Running total in the column to the right', act: total('running', 'right') }
    ] : []
    case 'Tables': return [{ label: 'Table', icon: Table, act: () => run('insert.table') }, { label: 'PivotTable', icon: Table2, act: () => run('insert.pivotTable') }]
    default: return info.numeric ? (['line', 'column', 'winLoss'] as const).map((k) => ({ label: { line: 'Line', column: 'Column', winLoss: 'Win/Loss' }[k], icon: { line: TrendingUp, column: ChartColumn, winLoss: GitCommitHorizontal }[k], title: 'A small chart per row, in the column to the right', act: () => call('quickSparklines', core.quickSparklines, [sheetId, range, k]) })) : []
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
  const [tab, setTab] = useState<(typeof TABS)[number]>('Formatting'), [ask, setAsk] = useState<Item | null>(null), [value, setValue] = useState('')
  const box = useRef<HTMLDivElement>(null), items = itemsOf(tab, target)
  const [pos, setPos] = useState({ left: at.x, top: at.y })
  useLayoutEffect(() => { const b = box.current?.getBoundingClientRect(); if (b) setPos({ left: Math.max(8, Math.min(at.x, window.innerWidth - b.width - 8)), top: Math.max(8, Math.min(at.y, window.innerHeight - b.height - 8)) }) }, [at, tab])
  useEffect(() => { box.current?.querySelector<HTMLElement>('[role=tab][aria-selected=true]')?.focus() }, [])
  useEffect(() => {
    const out = (e: PointerEvent) => { if (!box.current?.contains(e.target as Node)) closeQuick() }
    window.addEventListener('pointerdown', out, true)
    return () => window.removeEventListener('pointerdown', out, true)
  }, [])
  const act = (i: Item, v?: string) => {
    closeQuick()
    focusGrid()
    try { void Promise.resolve(i.act(v)).catch(say) } catch (e) { say(e) }
  }
  const choose = (i: Item) => { if (i.ask) { setAsk(i); setValue(target.info.numeric ? boxNumber(target.info.middle) : '') } else act(i) }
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
        if (e.key === 'Escape') { e.preventDefault(); if (ask) setAsk(null); else { closeQuick(); focusGrid() } return }
        const el = e.target as HTMLElement, all = (s: string) => [...(box.current?.querySelectorAll<HTMLElement>(s) ?? [])]
        if (el.getAttribute('role') === 'tab') { if (!step(e, all('[role=tab]')) && e.key === 'ArrowDown') { e.preventDefault(); all('.qa-item')[0]?.focus() } }
        else if (el.classList.contains('qa-item') && !step(e, all('.qa-item')) && e.key === 'ArrowUp') { e.preventDefault(); all('[aria-selected=true]')[0]?.focus() }
      }}>
      <div className="tabs-row" role="tablist">{TABS.map((x) => <button key={x} role="tab" aria-selected={x === tab} tabIndex={x === tab ? 0 : -1} className={`tab ${x === tab ? 'active' : ''}`} onClick={() => { setTab(x); setAsk(null) }}>{x}</button>)}</div>
      {ask ? (
        <form className="qa-ask" onSubmit={(e) => { e.preventDefault(); act(ask, value) }}>
          <label htmlFor="qa-value">{ask.ask}</label><input id="qa-value" autoFocus value={value} onFocus={(e) => e.currentTarget.select()} onChange={(e) => setValue(e.target.value)} />
          <button className="btn primary" disabled={!value.trim()}>OK</button>
        </form>
      ) : (
        <div className="qa-items">
          {items.length ? items.map((i) => <button key={i.label} className="qa-item" title={i.title ?? i.label} onClick={() => choose(i)}><i.icon size={20} strokeWidth={1.6} />{i.label}</button>) : <p className="muted" style={{ margin: 8 }}>The selection has no numbers for this.</p>}
        </div>
      )}
      <p className="qa-hint">{HINTS[tab]}</p>
    </div>
  )
}
