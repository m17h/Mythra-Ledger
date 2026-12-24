/** Data > Forecast Sheet: options with a live preview; Create makes the sheet. */
import { boxNumber, typedNumber } from '@core/commands/boxText'
import { useEffect, useState } from 'react'
import * as core from '@core/commands'
import { formatCellValue } from '@core/format'
import { jsDateToSerial, serialToParts } from '@core/model/dates'
import { Field, Modal } from '../dialogs/Modal'
import { errorText } from '../audit/parts'
import { useDoc } from '../state/doc'
import { call, Check, Problem, Radio, showSheet, usePicker, useTask } from './parts'

const pad = (n: number, w = 2) => String(n).padStart(w, '0')
const toDate = (s: number) => { const p = serialToParts(s); return `${pad(p.year, 4)}-${pad(p.month)}-${pad(p.day)}` }
const fromDate = (t: string) => { const [y, m, d] = t.split('-').map(Number); return y ? jsDateToSerial(new Date(y, m - 1, d)) : NaN }

export function ForecastDialog(): React.JSX.Element {
  const [first] = useState(() => { const d = useDoc.getState(); return { home: d.activeSheetId, range: d.selection.ranges[d.selection.ranges.length - 1] } })
  const home = first.home, pick = usePicker(home), task = useTask()
  const [timeline, setTimeline] = useState(''), [values, setValues] = useState(''), [facts, setFacts] = useState<core.ForecastSetup | null>(null), [problem, setProblem] = useState('')
  const [end, setEnd] = useState(''), [start, setStart] = useState(''), [bounds, setBounds] = useState(true), [level, setLevel] = useState('95')
  const [auto, setAuto] = useState<'auto' | 'manual'>('auto'), [season, setSeason] = useState(''), [stats, setStats] = useState(false)
  const [missing, setMissing] = useState<'interpolate' | 'zeros'>('interpolate'), [aggregate, setAggregate] = useState(1), [chart, setChart] = useState<'line' | 'column'>('line'), [more, setMore] = useState(false)
  const [preview, setPreview] = useState<core.ForecastPreview | null>(null)
  const show = (s: number, f = facts) => (f?.isDate ? toDate(s) : boxNumber(s))
  const read = (text: string) => { const v = facts?.isDate ? fromDate(text) : typedNumber(text); return facts?.isDate && Number.isFinite(v) ? v + (facts.last % 1) : v }
  const take = (f: core.ForecastSetup) => { setFacts(f); setProblem(''); setEnd(show(f.end, f)); setStart(show(f.last, f)); setSeason(String(f.season)) }

  useEffect(() => {
    let live = true
    call('forecastSetup', core.forecastSetup, [home, first.range], true).then((f) => { if (live) { const short = (r: string) => r.slice(r.lastIndexOf('!') + 1); setTimeline(short(f.timeline)); setValues(short(f.values)); take(f) } }, (e: unknown) => { if (live) setProblem(errorText(e)) })
    return () => { live = false }
  }, [])
  const refs = (t: string, v: string) => {
    if (!t.trim() || !v.trim()) return
    call('forecastFacts', core.forecastFacts, [home, t, v], true).then(take, (e: unknown) => { setFacts(null); setPreview(null); setProblem(errorText(e)) })
  }
  const options = (): core.ForecastOptions => {
    const e = read(end), s = read(start), conf = typedNumber(level) / 100
    if (!Number.isFinite(e)) throw new Error('Type when the forecast ends.')
    if (!Number.isFinite(s)) throw new Error('Type when the forecast starts.')
    return { timeline, values, end: e, start: s, confidence: bounds ? conf : null, season: auto === 'auto' ? 'auto' : typedNumber(season), missing, aggregate, statistics: stats, chart }
  }
  const key = JSON.stringify([facts && [facts.timeline, facts.values], end, start, bounds, level, auto, season, missing, aggregate])
  useEffect(() => {
    if (!facts) return
    let live = true
    const t = window.setTimeout(() => {
      void (async () => call('forecastPreview', core.forecastPreview, [home, options()], true))().then((p) => { if (live) { setPreview(p); setProblem('') } }, (e: unknown) => { if (live) { setPreview(null); setProblem(errorText(e)) } })
    }, 200)
    return () => { live = false; window.clearTimeout(t) }
  }, [key])
  const ok = () => task.go(async () => {
    if (!facts) throw new Error(problem || 'Choose a timeline and values.')
    const id = await call('createForecastSheet', core.createForecastSheet, [home, options()])
    showSheet(id, { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } })
    task.close()
  })
  const type = facts?.isDate ? 'date' : 'text'
  return (
    <Modal title="Create Forecast Worksheet" width={620} modeless okLabel="Create" onOk={ok}>
      {preview ? <Lines p={preview} format={facts?.format} column={chart === 'column'} /> : <div className="fc-chart row muted" style={{ justifyContent: 'center' }} role="status">{problem ? 'No preview' : 'Calculating…'}</div>}
      <div className="row gap">
        <div className="fc-legend flex"><span><i />Values</span><span><i className="f" />Forecast</span>{bounds && <span><i className="b" />Confidence bounds</span>}</div>
        <Radio name="fc-chart" value={chart} onChange={setChart} options={[['line', 'Line chart'], ['column', 'Column chart']]} />
      </div>
      <div className="wi-cols">
        <Field label="Forecast start:"><input type={type} value={start} disabled={!facts} onChange={(e) => setStart(e.target.value)} /></Field>
        <Field label="Forecast end:"><input type={type} value={end} disabled={!facts} onChange={(e) => setEnd(e.target.value)} /></Field>
      </div>
      <button className="btn" style={{ alignSelf: 'flex-start' }} aria-expanded={more} onClick={() => setMore(!more)}>{more ? '▾' : '▸'} Options</button>
      {more && (
        <div className="wi-cols">
          <Field label="Timeline range:"><input {...pick(timeline, (v) => { setTimeline(v); refs(v, values) })} /></Field>
          <Field label="Values range:"><input {...pick(values, (v) => { setValues(v); refs(timeline, v) })} /></Field>
          <div className="row gap"><Check label="Confidence interval" checked={bounds} onChange={setBounds} /><input className="wi-short" aria-label="Confidence level in percent" value={level} disabled={!bounds} onChange={(e) => setLevel(e.target.value)} />%</div>
          <div className="row gap wrap"><span className="field-label">Seasonality:</span><Radio name="fc-season" value={auto} onChange={setAuto} options={[['auto', facts && facts.season > 1 ? `Automatic (${facts.season})` : 'Automatic'], ['manual', 'Manual']]} /><input className="wi-short" aria-label="Points per season" value={season} disabled={auto === 'auto'} onChange={(e) => setSeason(e.target.value)} /></div>
          <Field label="Fill missing points using:"><select value={missing} onChange={(e) => setMissing(e.target.value as 'zeros')}><option value="interpolate">Interpolation</option><option value="zeros">Zeros</option></select></Field>
          <Field label="Aggregate duplicates using:"><select value={aggregate} onChange={(e) => setAggregate(+e.target.value)}>{core.FORECAST_AGGREGATES.map((a, i) => <option key={a} value={i + 1}>{a}</option>)}</select></Field>
          <Check label="Include forecast statistics" checked={stats} onChange={setStats} />
        </div>
      )}
      <Problem text={task.error || problem} />
    </Modal>
  )
}

const W = 590, H = 210, L = 52, B = 20
function Lines({ p, format, column }: { p: core.ForecastPreview; format?: string; column: boolean }): React.JSX.Element {
  const all = [p.values, p.forecast, p.lower, p.upper].flat().filter((v): v is number => v !== null), n = p.times.length
  let lo = all.reduce((a, b) => Math.min(a, b), Infinity), hi = all.reduce((a, b) => Math.max(a, b), -Infinity)
  if (column) { lo = Math.min(0, lo); hi = Math.max(0, hi) }
  if (!(hi > lo)) { lo -= 1; hi += 1 }
  const step = 10 ** Math.floor(Math.log10((hi - lo) / 3)), unit = [1, 2, 5, 10].map((k) => k * step).find((u) => (hi - lo) / u <= 5) ?? step * 10
  lo = Math.floor(lo / unit) * unit; hi = Math.ceil(hi / unit) * unit
  const x = (i: number) => L + ((i + 0.5) / n) * (W - L - 8), y = (v: number) => 8 + ((hi - v) / (hi - lo)) * (H - B - 12)
  const path = (v: (number | null)[]) => { let d = '', on = false; v.forEach((q, i) => { if (q === null) { on = false; return } d += `${on ? 'L' : 'M'}${x(i).toFixed(1)},${y(q).toFixed(1)}`; on = true }); return d }
  const ticks = Array.from({ length: Math.round((hi - lo) / unit) + 1 }, (_, i) => Number((lo + i * unit).toPrecision(12)))
  const label = (t: number) => formatCellValue(t, format).text
  const bars = (v: (number | null)[], cls: string) => { const w = Math.max(1, ((W - L) / n) * 0.7); return v.map((q, i) => (q === null ? null : <rect key={i} className={cls} style={{ fill: 'currentColor', stroke: 'none' }} x={x(i) - w / 2} width={w} y={Math.min(y(q), y(0))} height={Math.abs(y(q) - y(0))} />)) }
  return (
    <svg className="fc-chart" viewBox={`0 0 ${W} ${H}`} role="img" aria-label="Preview of the forecast">
      {ticks.map((t) => <g key={t}><line className="axis" x1={L} x2={W} y1={y(t)} y2={y(t)} /><text x={L - 6} y={y(t) + 3.5} textAnchor="end">{t.toLocaleString('en-US')}</text></g>)}
      {[0, Math.floor((n - 1) / 2), n - 1].map((i, k) => <text key={k} x={x(i)} y={H - 5} textAnchor={k === 0 ? 'start' : k === 2 ? 'end' : 'middle'}>{label(p.times[i])}</text>)}
      {column ? <><g className="fc-bar-v">{bars(p.values, '')}</g><g className="fc-bar-f">{bars(p.forecast.map((v, i) => (p.values[i] === null ? v : null)), '')}</g></> : <><path className="fc-values" d={path(p.values)} /><path className="fc-forecast" d={path(p.forecast)} /></>}
      <path className="fc-bound" d={path(p.lower)} /><path className="fc-bound" d={path(p.upper)} />
    </svg>
  )
}
