/**
 * Format pane, docked at the right while a chart is selected: the options of the element that is
 * selected in the chart (or picked in the box at the top). Every change is one undo step.
 */
import { regionalFormats } from '../format/numfmt'
import { typedNumber } from '@core/commands/boxText'
import { invariantFormula, localCode, localFormula, typedCode } from '@core/locale/formulaText'
import { useState } from 'react'
import { X } from 'lucide-react'
import { abilities, axisName, axisTitleOf, elementName, fillOf, isLineSeries, labelPositions, lineOf, listElements, parseElement, patchAxis, patchLabels, patchPoint, patchPointLabel, patchSeries, pointOf, setAxisTitle, setFill, setLine, setText, textOf, type ChartPatch } from '@core/charts/edit'
import { effectiveType, type ChartData } from '@core/charts/data'
import { autoGap, autoOverlap, AUTO_HOLE, autoBetween, CHARTEX, PIE_TYPES } from '@core/charts/defaults'
import { chartTitle, legendPosition } from '@core/charts/scene'
import { seriesLabels } from '@core/charts/labels'
import type { AxisFormat, AxisId, DashStyle, DateUnit, DisplayUnits, ErrorBars, LabelPosition, LineFormat, MarkerFormat, MarkerSymbol, PieSplit, TextFormat, TickMark, Trendline } from '@core/charts/types'
import { parseSheetRange } from '@core/model/address'
import type { ChartDef, ChartType } from '@core/model/types'
import { MOTION, motionState, usePresentValue } from '../motion/presence'
import { focusGrid } from '../grid/controller'
import { editChart } from './chartActions'
import { elementGroups, POSITION_LABELS, TREND_LABELS } from './elementMenu'
import { Check, Choice, ColorField, NumberField, Section, Slider, TextField } from './fields'
import { GradientFields, newGradient } from './GradientFields'
import { currentChart, selectElement, shownChart, useCharts, useCurrentChart } from './state'
import './charts.css'

/** What belongs to a series is named without it: the list below the title says whose it is. */
const PANE_TITLES: Record<string, string> = { series: 'Data Series', point: 'Data Point', labels: 'Data Labels', label: 'Data Label', trend: 'Trendline', trendLabel: 'Trendline Label', error: 'Error Bars' }

export function ChartFormatPane(): React.JSX.Element | null {
  const cur = useCurrentChart(), open = useCharts((s) => s.pane)
  const shown = usePresentValue(open ? cur : null, MOTION.base)
  if (!shown.value) return null
  return (
    <aside className="pv-pane chart-pane" data-motion="slide-right" data-state={motionState(shown.closing)} inert={shown.closing} aria-label="Format chart" onKeyDown={(e) => {
      e.stopPropagation()
      if (e.key === 'Escape') { e.preventDefault(); focusGrid() }
    }}>
      <Body {...(cur ?? shown.value)} />
    </aside>
  )
}

interface P { def: ChartDef; el: string; data: ChartData | undefined; set: (label: string, patch: ChartPatch | ((d: ChartDef) => ChartPatch)) => void }

function Body({ chart: def, element: el }: { sheetId: string; chart: ChartDef; element: string }): React.JSX.Element {
  const shown = shownChart(def.id), data = shown?.data, list = listElements(def, shown?.scene)
  const set: P['set'] = (label, patch) => editChart(label, typeof patch === 'function' ? (d) => patch(d) : patch)
  const p: P = { def, el, data, set }, e = parseElement(el)
  return (
    <>
      <div className="pv-pane-head"><span>Format {PANE_TITLES[e.kind] ?? elementName(def, el, data)}</span><button className="icon-btn" aria-label="Close" title="Close" onClick={() => { useCharts.setState({ pane: false }); focusGrid() }}><X size={14} /></button></div>
      <div className="pv-pane-body chart-pane-body" key={`${def.id} ${el}`}>
        <select className="cf-element" aria-label="Chart element" value={el} onChange={(x) => selectElement(x.target.value)}>
          {[...list, ...(list.includes(el) ? [] : [el])].map((id) => <option key={id} value={id}>{elementName(def, id, data)}</option>)}
        </select>
        {def.from3d && el === 'area' && <p className="cf-note">This chart is a {def.from3d} chart in its file. It is shown flat here. The file keeps the 3-D look as long as the chart type is not changed.</p>}
        <Options {...p} kind={e.kind} />
        {fillOf(def, el) && <Fill {...p} />}
        {lineOf(def, el) && <Line {...p} />}
        {e.kind === 'series' && isLineSeries(def, e.series!) && <Marker {...p} k={e.series!} />}
        {textOf(def, el) && <Text {...p} />}
        {el === 'area' && <AltText {...p} />}
      </div>
    </>
  )
}

const percent = (v: number | undefined) => Math.round((v ?? 0) * 100)

const toGradient = (color = 'accent1') => { const gradient = newGradient(color); return { gradient, color: gradient.stops[0].color, transparency: undefined } }

function Fill({ def, el, set }: P): React.JSX.Element {
  const f = fillOf(def, el)!, mode = f.none ? 'none' : f.gradient ? 'gradient' : f.color ? 'solid' : 'auto'
  const change = (patch: Parameters<typeof setFill>[2]) => set('Fill', (d) => setFill(d, el, patch))
  return (
    <Section title="Fill">
      <Choice label="Fill" value={mode} options={[['auto', 'Automatic'], ['none', 'No fill'], ['solid', 'Solid fill'], ['gradient', 'Gradient fill']]} onPick={(v) => change(v === 'auto' ? null : v === 'none' ? { none: true, color: undefined } : v === 'gradient' ? toGradient(f.color) : { none: undefined, color: f.color ?? 'accent1' })} />
      {f.gradient && mode === 'gradient' && <GradientFields gradient={f.gradient} onChange={(gradient) => change({ gradient, color: gradient.stops[0].color })} />}
      {(mode === 'auto' || mode === 'solid') && <ColorField label="Color" value={f.color} onPick={(c) => change({ color: c })} />}
      {(mode === 'auto' || mode === 'solid') && <Slider label="Transparency" min={0} max={100} value={percent(f.transparency)} onCommit={(v) => change({ transparency: v ? v / 100 : undefined })} />}
    </Section>
  )
}

const DASHES: [DashStyle, string][] = [['solid', 'Solid'], ['sysDot', 'Round dot'], ['sysDash', 'Square dot'], ['dash', 'Dash'], ['dashDot', 'Dash dot'], ['lgDash', 'Long dash'], ['lgDashDot', 'Long dash dot'], ['lgDashDotDot', 'Long dash dot dot']]
function LineOptions({ l, change, title }: { l: LineFormat; change: (patch: Partial<LineFormat> | null) => void; title: string }): React.JSX.Element {
  const mode = l.none ? 'none' : l.gradient ? 'gradient' : l.color ? 'solid' : 'auto'
  return (
    <Section title={title}>
      <Choice label={title} value={mode} options={[['auto', 'Automatic'], ['none', 'No line'], ['solid', 'Solid line'], ['gradient', 'Gradient line']]} onPick={(v) => change(v === 'auto' ? null : v === 'none' ? { none: true, color: undefined } : v === 'gradient' ? toGradient(l.color) : { none: undefined, color: l.color ?? 'accent1' })} />
      {mode !== 'none' && (
        <>
          {l.gradient ? <GradientFields gradient={l.gradient} onChange={(gradient) => change({ gradient, color: gradient.stops[0].color })} /> : <ColorField label="Color" value={l.color} onPick={(c) => change({ color: c })} />}
          <NumberField label="Width (pt)" value={l.width} auto="Automatic" min={0} max={100} onCommit={(width) => change({ width })} />
          <Choice label="Dash type" value={l.dash ?? 'solid'} options={DASHES} onPick={(dash) => change({ dash: dash === 'solid' ? undefined : dash })} />
          {!l.gradient && <Slider label="Transparency" min={0} max={100} value={percent(l.transparency)} onCommit={(v) => change({ transparency: v ? v / 100 : undefined })} />}
        </>
      )}
    </Section>
  )
}
function Line({ def, el, set }: P): React.JSX.Element {
  return <LineOptions title={fillOf(def, el) ? 'Border' : 'Line'} l={lineOf(def, el)!} change={(patch) => set('Line', (d) => setLine(d, el, patch))} />
}

const SYMBOLS: [MarkerSymbol | 'default', string][] = [['default', 'Automatic'], ['none', 'None'], ['circle', 'Circle'], ['square', 'Square'], ['diamond', 'Diamond'], ['triangle', 'Triangle'], ['x', 'X'], ['star', 'Star'], ['plus', 'Plus'], ['dash', 'Long bar'], ['dot', 'Short bar']]
function Marker({ def, k, set }: P & { k: number }): React.JSX.Element {
  const m = def.series[k].marker, change = (patch: Partial<MarkerFormat>) => set('Marker', (d) => patchSeries(d, k, { marker: clean({ ...d.series[k].marker, ...patch }) }))
  return (
    <Section title="Marker">
      <Choice label="Type" value={m?.symbol ?? 'default'} options={SYMBOLS} onPick={(v) => change({ symbol: v === 'default' ? undefined : v })} />
      {m?.symbol !== 'none' && (
        <>
          <NumberField label="Size" value={m?.size} auto="5" min={2} max={72} onCommit={(size) => change({ size })} />
          <ColorField label="Fill color" value={m?.fill?.color} onPick={(color) => change({ fill: color ? { color } : undefined })} />
          <ColorField label="Border color" value={m?.line?.color} onPick={(color) => change({ line: color ? { ...m?.line, color } : undefined })} />
        </>
      )}
    </Section>
  )
}
const clean = <T extends object>(o: T): T | undefined => { const n = Object.fromEntries(Object.entries(o).filter(([, v]) => v !== undefined)); return Object.keys(n).length ? (n as T) : undefined }

const FONTS = ['', 'Aptos', 'Arial', 'Calibri', 'Cambria', 'Consolas', 'Courier New', 'Georgia', 'Segoe UI', 'Tahoma', 'Times New Roman', 'Trebuchet MS', 'Verdana']
function Text({ def, el, set }: P): React.JSX.Element {
  const t = textOf(def, el)!, change = (patch: Partial<TextFormat>) => set('Text', (d) => setText(d, el, patch)), fonts = t.font && !FONTS.includes(t.font) ? [t.font, ...FONTS] : FONTS
  return (
    <Section title={el === 'area' ? 'Text of the Whole Chart' : 'Text'}>
      <Choice label="Font" value={t.font ?? ''} options={fonts.map((f) => [f, f || 'Automatic'] as const)} onPick={(font) => change({ font: font || undefined })} />
      <NumberField label="Size (pt)" value={t.size} auto="Automatic" min={1} max={409} onCommit={(size) => change({ size })} />
      <ColorField label="Color" value={t.color} onPick={(color) => change({ color })} />
      <Check label="Bold" checked={!!t.bold} onChange={(v) => change({ bold: v || undefined })} />
      <Check label="Italic" checked={!!t.italic} onChange={(v) => change({ italic: v || undefined })} />
    </Section>
  )
}
function AltText({ def, set }: P): React.JSX.Element {
  return (
    <Section title="Alt Text">
      <TextField label="Title" wide value={def.altTitle ?? ''} onCommit={(v) => set('Alt text', { altTitle: v || undefined })} />
      <TextField label="Description" wide value={def.alt ?? ''} onCommit={(v) => set('Alt text', { alt: v || undefined })} />
    </Section>
  )
}

/** A cell reference as typed, stored without "="; an error text when it is none. */
export function readRefText(text: string): { ref?: string; error?: string } {
  const t = text.trim().replace(/^=/, '')
  if (!t) return {}
  return parseSheetRange(t) ? { ref: t } : { error: 'Type a cell such as =Sheet1!$A$1.' }
}
function FromCell({ value, onSet }: { value: string | undefined; onSet: (ref: string | undefined) => void }): React.JSX.Element {
  return <TextField label="From cell" mono value={value ? `=${value}` : ''} placeholder="=Sheet1!$A$1" onCommit={(t) => { const r = readRefText(t); if (r.error) return r.error; onSet(r.ref) }} />
}

function Options(p: P & { kind: string }): React.JSX.Element | null {
  const e = parseElement(p.el)
  switch (p.kind) {
    case 'area': return <AreaOptions {...p} />
    case 'title': return <TitleOptions {...p} />
    case 'legend': case 'legendEntry': return <LegendOptions {...p} />
    case 'axis': case 'units': return <AxisOptions key={e.axis} {...p} id={e.axis!} />
    case 'axisTitle': return <AxisTitleOptions {...p} id={e.axis!} />
    case 'series': return <SeriesOptions {...p} k={e.series!} />
    case 'point': return <PointOptions {...p} k={e.series!} i={e.index!} />
    case 'labels': return <LabelOptions {...p} k={e.series!} />
    case 'label': return <PointLabelOptions {...p} k={e.series!} i={e.index!} />
    case 'trend': case 'trendLabel': return <TrendOptions {...p} k={e.series!} j={e.index!} />
    case 'error': return <ErrorOptions {...p} k={e.series!} j={e.index!} />
    case 'table': return <TableOptions {...p} />
    case 'upBars': case 'downBars': return <Section title="Up/Down Bars"><NumberField label="Gap width (%)" value={p.def.upDownBars?.gapWidth} auto="150" min={0} max={500} onCommit={(gapWidth) => p.set('Gap width', (d) => ({ upDownBars: clean({ ...d.upDownBars, gapWidth }) ?? {} }))} /></Section>
    case 'plot': return p.def.plotLayout ? <Section title="Position"><button className="btn" onClick={() => p.set('Plot area position', { plotLayout: undefined })}>Automatic position</button></Section> : null
  }
  return null
}

function AreaOptions({ def, data, set }: P): React.JSX.Element {
  const groups = elementGroups(def, shownChart(def.id), undefined, editChart, selectElement)
  return (
    <Section title="Chart Options">
      <div className="cf-elements">{groups.map((g) => <Check key={g.id} label={g.label} checked={g.on} onChange={(v) => set(g.label, g.toggle(v))} />)}</div>
      {!CHARTEX.has(def.type) && <Check label="Rounded corners" checked={!!def.area?.rounded} onChange={(v) => set('Rounded corners', (d) => ({ area: clean({ ...d.area, rounded: v || undefined }) }))} />}
      {data?.pivot && <Check label="Field buttons" checked={def.pivot?.buttons !== false} onChange={(v) => set('Field buttons', (d) => ({ pivot: { ...d.pivot!, buttons: v ? undefined : false } }))} />}
    </Section>
  )
}
function TitleOptions({ def, data, set }: P): React.JSX.Element {
  return (
    <Section title="Title Options">
      <TextField label="Text" wide disabled={!!def.titleRef} value={data ? chartTitle(def, data) : def.title ?? ''} onCommit={(v) => set('Chart title', { title: v })} />
      <FromCell value={def.titleRef} onSet={(titleRef) => set('Chart title', { titleRef, ...(titleRef ? {} : { title: data ? chartTitle(def, data) || undefined : undefined }) })} />
      <Check label="Let the title overlap the chart" checked={!!def.titleOverlay} onChange={(v) => set('Chart title', { titleOverlay: v || undefined })} />
      {def.titleLayout && <button className="btn" onClick={() => set('Chart title', { titleLayout: undefined })}>Automatic position</button>}
    </Section>
  )
}
function LegendOptions({ def, data, set }: P): React.JSX.Element {
  const pos = data ? legendPosition(def, data) : def.legend ?? 'bottom'
  return (
    <Section title="Legend Options">
      <Choice label="Position" value={pos === 'none' ? 'bottom' : pos} options={[['top', 'Top'], ['bottom', 'Bottom'], ['left', 'Left'], ['right', 'Right']]} onPick={(legend) => set('Legend', { legend, legendLayout: undefined })} />
      <Check label="Let the legend overlap the chart" checked={!!def.legendOverlay} onChange={(v) => set('Legend', { legendOverlay: v || undefined })} />
      {!!def.legendHidden?.length && <button className="btn" onClick={() => set('Legend', { legendHidden: undefined })}>Show all entries again</button>}
      {def.legendLayout && <button className="btn" onClick={() => set('Legend', { legendLayout: undefined })}>Automatic position</button>}
    </Section>
  )
}
function AxisTitleOptions({ def, data, set, id }: P & { id: AxisId }): React.JSX.Element {
  const ref = def.axes?.[id]?.titleRef
  return (
    <Section title="Title Options">
      <TextField label="Text" wide disabled={!!ref} value={(ref ? data?.titles?.[id] : axisTitleOf(def, id)) ?? ''} onCommit={(v) => set('Axis title', (d) => setAxisTitle(d, id, v))} />
      <FromCell value={ref} onSet={(titleRef) => set('Axis title', (d) => patchAxis(d, id, { titleRef }))} />
      {def.axes?.[id]?.titleLayout && <button className="btn" onClick={() => set('Axis title', (d) => patchAxis(d, id, { titleLayout: undefined }))}>Automatic position</button>}
    </Section>
  )
}

const TICKS: [TickMark, string][] = [['none', 'None'], ['inside', 'Inside'], ['outside', 'Outside'], ['cross', 'Cross']]
const UNITS: ['' | DisplayUnits, string][] = [['', 'None'], ['hundreds', 'Hundreds'], ['thousands', 'Thousands'], ['tenThousands', '10 000'], ['hundredThousands', '100 000'], ['millions', 'Millions'], ['tenMillions', '10 000 000'], ['hundredMillions', '100 000 000'], ['billions', 'Billions'], ['trillions', 'Trillions']]
const DATE_UNITS: ['' | DateUnit, string][] = [['', 'Automatic'], ['days', 'Days'], ['months', 'Months'], ['years', 'Years']]
const OTHER: Record<AxisId, AxisId> = { cat: 'val', val: 'cat', cat2: 'val2', val2: 'cat2' }

function AxisOptions({ def, data, set, id }: P & { id: AxisId }): React.JSX.Element {
  const f = def.axes?.[id] ?? {}, xy = def.type === 'scatter' || def.type === 'bubble', ex = CHARTEX.has(def.type), scale = id === 'val' || id === 'val2' || xy, secondary = id === 'cat2' || id === 'val2'
  const change = (patch: Partial<AxisFormat>, label = 'Axis options') => set(label, (d) => patchAxis(d, id, patch))
  // Excel draws tick marks on the axis line: an axis without one gets it.
  const ticks = (patch: Partial<AxisFormat>) => change({ ...patch, ...(Object.values(patch).some((v) => v && v !== 'none') && scale && !f.line ? { line: { color: 'tx1 lumMod:25000 lumOff:75000' } } : {}) }, 'Tick marks')
  const other = OTHER[id], cross = def.axes?.[other]?.crosses, auto = shownChart(def.id)?.scene.valueScale, val = id === 'val' && auto
  const dates = !!data?.dates && f.type !== 'text', isDate = !scale && (f.type === 'date' || (f.type === undefined && dates))
  const crossMode = cross === undefined ? 'auto' : cross === 'min' || cross === 'max' ? cross : 'at'
  return (
    <>
      <Section title="Axis Options">
        <Check label="Show this axis" checked={id === 'cat2' ? f.hidden === false : !f.hidden} onChange={(v) => change({ hidden: id === 'cat2' ? (v ? false : undefined) : v ? undefined : true }, 'Axes')} />
        {scale && (
          <>
            <NumberField label="Minimum" value={f.min} auto={val ? `Auto (${val.min})` : 'Auto'} onCommit={(min) => change({ min })} />
            <NumberField label="Maximum" value={f.max} auto={val ? `Auto (${val.max})` : 'Auto'} onCommit={(max) => change({ max })} />
            <NumberField label="Major unit" value={f.major} auto={val && val.ticks.length > 1 && !f.log ? `Auto (${+(val.ticks[1] - val.ticks[0]).toPrecision(12)})` : 'Auto'} min={1e-300} onCommit={(major) => change({ major })} />
            {!ex && <NumberField label="Minor unit" value={f.minor} auto="Auto" min={1e-300} onCommit={(minor) => change({ minor })} />}
          </>
        )}
        {!scale && !ex && def.type !== 'radar' && (
          <>
            <Choice label="Axis type" value={f.type ?? 'auto'} options={[['auto', 'Automatic from data'], ['text', 'Text axis'], ['date', 'Date axis']]} onPick={(v) => change({ type: v === 'auto' ? undefined : v })} />
            {isDate ? (
              <>
                <Choice label="Base unit" value={f.baseUnit ?? ''} options={DATE_UNITS} onPick={(v) => change({ baseUnit: v || undefined })} />
                <NumberField label="Major unit" value={f.major} auto="Auto" min={1} onCommit={(major) => change({ major, ...(major ? { majorUnit: f.majorUnit ?? 'months' } : { majorUnit: undefined }) })} />
                {f.major !== undefined && <Choice label="of" value={f.majorUnit ?? 'months'} options={DATE_UNITS.slice(1) as [DateUnit, string][]} onPick={(majorUnit) => change({ majorUnit })} />}
                <NumberField label="Minor unit" value={f.minor} auto="Auto" min={1} onCommit={(minor) => change({ minor, ...(minor ? { minorUnit: f.minorUnit ?? 'days' } : { minorUnit: undefined }) })} />
                {f.minor !== undefined && <Choice label="of" value={f.minorUnit ?? 'days'} options={DATE_UNITS.slice(1) as [DateUnit, string][]} onPick={(minorUnit) => change({ minorUnit })} />}
              </>
            ) : (
              <>
                <NumberField label="Label every" value={f.labelInterval} auto="Auto" min={1} max={31999} onCommit={(v) => change({ labelInterval: v && Math.round(v) })} />
                <NumberField label="Tick mark every" value={f.tickInterval} auto="Auto" min={1} max={31999} onCommit={(v) => change({ tickInterval: v && Math.round(v) })} />
                {!!data?.levels && <Check label="Multi-level category labels" checked={f.multiLevel !== false} onChange={(v) => change({ multiLevel: v ? undefined : false })} />}
              </>
            )}
            <Choice label="Axis position" value={(def.axes?.[secondary ? 'val2' : 'val']?.between ?? autoBetween(def)) ? 'between' : 'on'} options={[['between', 'Between tick marks'], ['on', 'On tick marks']]} onPick={(v) => set('Axis options', (d) => patchAxis(d, secondary ? 'val2' : 'val', { between: v === 'between' }))} />
          </>
        )}
        {!ex && def.type !== 'radar' && (
          <>
            <Choice label={`${axisName(def, other).replace(/^Secondary /, '')} crosses`} value={crossMode} options={[['auto', 'Automatic'], ['at', scale ? 'At axis value' : 'At category number'], ['min', scale ? 'At minimum value' : 'At first category'], ['max', scale ? 'At maximum value' : 'At last category']]} onPick={(v) => set('Axis crosses', (d) => patchAxis(d, other, { crosses: v === 'auto' ? undefined : v === 'at' ? (scale ? val ? val.min : 0 : 1) : v }))} />
            {crossMode === 'at' && <NumberField label="Crosses at" value={cross as number} onCommit={(v) => set('Axis crosses', (d) => patchAxis(d, other, { crosses: v }))} />}
          </>
        )}
        {scale && !ex && (
          <>
            <Choice label="Display units" value={typeof f.displayUnits === 'string' ? f.displayUnits : ''} options={UNITS} onPick={(v) => change({ displayUnits: v || undefined })} />
            {f.displayUnits && <Check label="Show display units label on chart" checked={f.unitsLabel !== false} onChange={(v) => change({ unitsLabel: v ? undefined : false })} />}
            {def.type !== 'radar' && <Check label="Logarithmic scale" checked={!!f.log} onChange={(v) => change({ log: v ? 10 : undefined })} />}
            {f.log && <NumberField label="Base" value={f.log} min={2} max={1000} onCommit={(log) => change({ log })} />}
          </>
        )}
        {!ex && def.type !== 'radar' && <Check label={scale ? 'Values in reverse order' : 'Categories in reverse order'} checked={!!f.reverse} onChange={(v) => change({ reverse: v || undefined })} />}
        {ex && !scale && <NumberField label="Gap width (%)" value={def.gapWidth} auto={String(autoGap(def))} min={0} max={500} onCommit={(gapWidth) => set('Gap width', { gapWidth })} />}
      </Section>
      {def.type === 'histogram' || def.type === 'pareto' ? id === 'cat' && <BinOptions def={def} set={set} /> : null}
      <Section title="Tick Marks">
        <Choice label="Major type" value={f.majorTick ?? 'none'} options={TICKS} onPick={(v) => ticks({ majorTick: v === 'none' ? undefined : v })} />
        <Choice label="Minor type" value={f.minorTick ?? 'none'} options={TICKS} onPick={(v) => ticks({ minorTick: v === 'none' ? undefined : v })} />
      </Section>
      <Section title="Labels">
        {ex ? <Check label="Show labels" checked={f.labels !== 'none'} onChange={(v) => change({ labels: v ? undefined : 'none' }, 'Axis labels')} /> : <Choice label="Label position" value={f.labels ?? 'nextTo'} options={[['nextTo', 'Next to axis'], ['high', 'High'], ['low', 'Low'], ['none', 'None']]} onPick={(v) => change({ labels: v === 'nextTo' ? undefined : v }, 'Axis labels')} />}
        {def.type !== 'radar' && <NumberField label="Custom angle (°)" value={f.rotation} auto="Automatic" min={-90} max={90} onCommit={(rotation) => change({ rotation }, 'Axis labels')} />}
        <NumberFormat value={f.numberFormat} onSet={(numberFormat) => change({ numberFormat }, 'Number format')} />
      </Section>
    </>
  )
}
function BinOptions({ def, set }: Pick<P, 'def' | 'set'>): React.JSX.Element {
  const b = def.bins, by = b?.by ?? (def.type === 'pareto' && def.series[0]?.categories ? 'category' : 'auto'), change = (patch: Partial<NonNullable<ChartDef['bins']>>) => set('Bins', { bins: clean({ ...b, by, ...patch }) as ChartDef['bins'] })
  return (
    <Section title="Bins">
      <Choice label="Bins" value={by} options={[['category', 'By category'], ['auto', 'Automatic'], ['width', 'Bin width'], ['count', 'Number of bins']]} onPick={(v) => change({ by: v, width: v === 'width' ? b?.width ?? 10 : undefined, count: v === 'count' ? b?.count ?? 5 : undefined })} />
      {by === 'width' && <NumberField label="Bin width" value={b?.width} min={1e-300} onCommit={(width) => change({ width })} />}
      {by === 'count' && <NumberField label="Number of bins" value={b?.count} min={1} max={1000} onCommit={(v) => change({ count: v && Math.round(v) })} />}
      {by !== 'category' && <NumberField label="Overflow bin" value={b?.overflow} auto="None" onCommit={(overflow) => change({ overflow })} />}
      {by !== 'category' && <NumberField label="Underflow bin" value={b?.underflow} auto="None" onCommit={(underflow) => change({ underflow })} />}
    </Section>
  )
}

const US_FORMATS: [string, string][] = [['', 'Linked to source'], ['General', 'General'], ['0', 'Number (1234)'], ['#,##0', 'Number (1,234)'], ['#,##0.00', 'Number (1,234.56)'], ['$#,##0', 'Currency ($1,234)'], ['0%', 'Percentage (12%)'], ['0.0%', 'Percentage (12.3%)'], ['m/d/yyyy', 'Date (3/14/2024)'], ['mmm yy', 'Month (Mar 24)'], ['0.00E+00', 'Scientific (1.23E+03)']]
function NumberFormat({ value, onSet }: { value: string | undefined; onSet: (v: string | undefined) => void }): React.JSX.Element {
  const FORMATS = regionalFormats(US_FORMATS), listed = FORMATS.some(([f]) => f === (value ?? '')), [custom, setCustom] = useState(!listed)
  return (
    <>
      <Choice label="Number format" value={custom || !listed ? '\u0000' : value ?? ''} options={[...FORMATS, ['\u0000', 'Custom']]} onPick={(v) => { if (v === '\u0000') setCustom(true); else { setCustom(false); onSet(v || undefined) } }} />
      {(custom || !listed) && <TextField label="Format code" mono value={localCode(value ?? 'General')} onCommit={(v) => { if (!v.trim()) return 'Type a format code.'; onSet(typedCode(v, value)) }} />}
    </>
  )
}

const COMBO_TYPES: [ChartType, string][] = [['column', 'Column'], ['line', 'Line'], ['area', 'Area'], ['bar', 'Bar'], ['scatter', 'Scatter']]
function SeriesOptions({ def, data, set, k }: P & { k: number }): React.JSX.Element {
  const s = def.series[k], t = effectiveType(def, k), can = abilities(def), bars = t === 'column' || t === 'bar', second = !!s.secondaryAxis, pie = PIE_TYPES.has(def.type)
  const change = (label: string, patch: Partial<ChartDef['series'][number]>) => set(label, (d) => patchSeries(d, k, patch))
  const gap = second ? 'gapWidth2' : 'gapWidth', lap = second ? 'overlap2' : 'overlap'
  const groups = elementGroups(def, shownChart(def.id), k, editChart, selectElement).filter((g) => g.id === 'labels' || g.id === 'trend' || g.id === 'error')
  return (
    <Section title="Series Options">
      {def.type === 'combo' && <Choice label="Chart type" value={t} options={COMBO_TYPES.filter(([x]) => x !== 'bar' && x !== 'scatter' || x === t)} onPick={(chartType) => change('Series chart type', { chartType })} />}
      {can.secondary && <Choice label="Plot series on" value={second ? 'second' : 'first'} options={[['first', 'Primary axis'], ['second', 'Secondary axis']]} onPick={(v) => change('Secondary axis', { secondaryAxis: v === 'second' || undefined })} />}
      {bars && !CHARTEX.has(def.type) && <NumberField label="Series overlap (%)" value={def[lap]} auto={String(autoOverlap(def, t))} min={-100} max={100} onCommit={(v) => set('Series overlap', { [lap]: v })} />}
      {(bars || def.type === 'waterfall' || def.type === 'funnel' || def.type === 'boxWhisker') && <NumberField label="Gap width (%)" value={def[gap]} auto={String(autoGap(def, t))} min={0} max={500} onCommit={(v) => set('Gap width', { [gap]: v })} />}
      {bars && !CHARTEX.has(def.type) && def.series.length === 1 && <Check label="Vary colors by point" checked={!!def.varyColors} onChange={(v) => set('Vary colors by point', { varyColors: v || undefined })} />}
      {isLineSeries(def, k) && t !== 'radar' && <Check label="Smoothed line" checked={s.smooth ?? def.style?.smooth === true} onChange={(v) => change('Smoothed line', { smooth: v || (def.style?.smooth ? false : undefined) })} />}
      {pie && <Slider label="First slice angle" min={0} max={360} unit="°" value={def.firstSlice ?? 0} onCommit={(v) => set('First slice angle', { firstSlice: v || undefined })} />}
      {pie && <Slider label="Explosion" min={0} max={400} value={s.explosion ?? 0} onCommit={(v) => change('Pie explosion', { explosion: v || undefined })} />}
      {def.type === 'doughnut' && <Slider label="Doughnut hole size" min={10} max={90} value={def.hole ?? AUTO_HOLE} onCommit={(hole) => set('Doughnut hole size', { hole })} />}
      {(def.type === 'pieOfPie' || def.type === 'barOfPie') && <SplitOptions def={def} set={set} />}
      {def.type === 'bubble' && (
        <>
          <NumberField label="Scale bubbles to (%)" value={def.bubbleScale} auto="100" min={0} max={300} onCommit={(bubbleScale) => set('Bubble size', { bubbleScale })} />
          <Choice label="Size stands for" value={def.bubbleSizeIsWidth ? 'width' : 'area'} options={[['area', 'Area of bubbles'], ['width', 'Width of bubbles']]} onPick={(v) => set('Bubble size', { bubbleSizeIsWidth: v === 'width' || undefined })} />
        </>
      )}
      {def.type === 'waterfall' && <Check label="Show connector lines" checked={def.connectors !== false} onChange={(v) => set('Connector lines', { connectors: v ? undefined : false })} />}
      {def.type === 'treemap' && <Choice label="Label options" value={def.parentLabels ?? 'overlapping'} options={[['none', 'None'], ['banner', 'Banner'], ['overlapping', 'Overlapping']]} onPick={(parentLabels) => set('Label options', { parentLabels })} />}
      {def.type === 'surface' && <Check label="Lines only" checked={!!def.wireframe} onChange={(v) => set('Wireframe', { wireframe: v || undefined })} />}
      {(def.type === 'histogram' || def.type === 'pareto') && <BinOptions def={def} set={set} />}
      {def.type === 'boxWhisker' && <BoxOptions def={def} set={set} />}
      {groups.map((g) => <Check key={g.id} label={g.label} checked={g.on} onChange={(v) => set(g.label, g.toggle(v))} />)}
      {!data?.pivot && <p className="cf-note">Values: <span className="mono">{s.values}</span></p>}
    </Section>
  )
}
function SplitOptions({ def, set }: Pick<P, 'def' | 'set'>): React.JSX.Element {
  const s = def.split ?? { by: 'auto' as const }, change = (patch: Partial<PieSplit>) => set('Second plot', { split: clean({ ...s, ...patch }) as PieSplit })
  return (
    <>
      <Choice label="Split series by" value={s.by} options={[['auto', 'Automatic'], ['position', 'Position'], ['value', 'Value'], ['percent', 'Percentage value'], ...(s.by === 'custom' ? [['custom', 'Custom'] as const] : [])]} onPick={(by) => change({ by, points: undefined, at: by === 'auto' ? undefined : by === 'percent' ? 10 : by === 'position' ? 3 : 0 })} />
      {s.by !== 'auto' && s.by !== 'custom' && <NumberField label={s.by === 'position' ? 'Values in second plot' : 'Values less than'} value={s.at} min={0} onCommit={(at) => change({ at })} />}
      <NumberField label="Second plot size (%)" value={s.size} auto="75" min={5} max={200} onCommit={(size) => change({ size })} />
    </>
  )
}
function BoxOptions({ def, set }: Pick<P, 'def' | 'set'>): React.JSX.Element {
  const b = def.box ?? {}, change = (patch: Partial<typeof b>) => set('Box options', { box: clean({ ...b, ...patch }) })
  return (
    <>
      <Check label="Show inner points" checked={!!b.innerPoints} onChange={(v) => change({ innerPoints: v || undefined })} />
      <Check label="Show outlier points" checked={b.outliers !== false} onChange={(v) => change({ outliers: v ? undefined : false })} />
      <Check label="Show mean markers" checked={b.mean !== false} onChange={(v) => change({ mean: v ? undefined : false })} />
      <Check label="Show mean line" checked={!!b.meanLine} onChange={(v) => change({ meanLine: v || undefined })} />
      <Choice label="Quartile calculation" value={b.inclusive ? 'inclusive' : 'exclusive'} options={[['inclusive', 'Inclusive median'], ['exclusive', 'Exclusive median']]} onPick={(v) => change({ inclusive: v === 'inclusive' || undefined })} />
    </>
  )
}
function PointOptions({ def, set, k, i }: P & { k: number; i: number }): React.JSX.Element | null {
  const pt = pointOf(def, k, i)
  if (PIE_TYPES.has(def.type)) return <Section title="Point Options"><Slider label="Point explosion" min={0} max={400} value={pt?.explosion ?? def.series[k].explosion ?? 0} onCommit={(v) => set('Point explosion', (d) => patchPoint(d, k, i, { explosion: v || (d.series[k].explosion ? 0 : undefined) }))} /></Section>
  if (def.type === 'waterfall') return <Section title="Point Options"><Check label="Set as total" checked={!!def.series[k].subtotals?.includes(i)} onChange={(v) => set('Set as total', (d) => { const rest = (d.series[k].subtotals ?? []).filter((x) => x !== i), next = v ? [...rest, i].sort((a, b) => a - b) : rest; return patchSeries(d, k, { subtotals: next.length ? next : undefined }) })} /></Section>
  return null
}

const SEPARATORS: [string, string][] = [['', 'Automatic'], [', ', ', (comma)'], ['; ', '; (semicolon)'], ['. ', '. (period)'], ['\n', '(New line)'], [' ', '(space)']]
function LabelOptions({ def, data, set, k }: P & { k: number }): React.JSX.Element {
  const l = seriesLabels(def, k) ?? {}, places = labelPositions(def, k), pie = PIE_TYPES.has(def.type), ex = CHARTEX.has(def.type), plain = !l.value && !l.category && !l.series && !l.percent && !l.bubbleSize && !l.cells
  const value = plain && !pie ? true : !!l.value, share = plain && pie ? true : !!l.percent
  // Choosing the first content spells out what the label showed by itself.
  const change = (patch: Parameters<typeof patchLabels>[2]) => set('Data labels', (d) => patchLabels(d, k, patch))
  const says = (patch: Parameters<typeof patchLabels>[2]) => change({ value: value || undefined, percent: share || undefined, ...patch })
  const on = (v: boolean) => v || undefined
  return (
    <Section title="Label Options">
      {!ex && <TextField label="Value from cells" mono value={l.cells ? `=${l.cells}` : ''} placeholder="=Sheet1!$D$2:$D$9" onCommit={(t) => { const r = readRefText(t); if (r.error) return 'Type a range such as =Sheet1!$D$2:$D$9.'; says({ cells: r.ref }) }} />}
      <Check label="Series name" checked={!!l.series} onChange={(v) => says({ series: on(v) })} />
      <Check label={def.type === 'scatter' || def.type === 'bubble' ? 'X value' : 'Category name'} checked={!!l.category} onChange={(v) => says({ category: on(v) })} />
      <Check label={def.type === 'scatter' || def.type === 'bubble' ? 'Y value' : 'Value'} checked={value} onChange={(v) => says({ value: on(v) })} />
      {pie && <Check label="Percentage" checked={share} onChange={(v) => says({ percent: on(v) })} />}
      {def.type === 'bubble' && <Check label="Bubble size" checked={!!l.bubbleSize} onChange={(v) => says({ bubbleSize: on(v) })} />}
      {!ex && <Check label="Legend key" checked={!!l.legendKey} onChange={(v) => change({ legendKey: on(v) })} />}
      {!ex && <Check label="Show leader lines" checked={l.leaderLines !== false} onChange={(v) => change({ leaderLines: v ? undefined : false })} />}
      <Choice label="Separator" value={l.separator ?? ''} options={SEPARATORS.some(([x]) => x === (l.separator ?? '')) ? SEPARATORS : [...SEPARATORS, [l.separator!, l.separator!]]} onPick={(v) => change({ separator: v || undefined })} />
      {places.length > 0 && <Choice label="Label position" value={l.position ?? ''} options={[['', 'Automatic'], ...places.map((x) => [x, POSITION_LABELS[x]] as [LabelPosition, string])]} onPick={(v) => change({ position: (v as LabelPosition) || undefined })} />}
      <NumberFormat value={l.numberFormat} onSet={(numberFormat) => change({ numberFormat })} />
      {data && l.cells && !data.series[k]?.labelTexts?.some(Boolean) && <p className="cf-note">The cells for the labels are empty.</p>}
    </Section>
  )
}
function PointLabelOptions({ def, set, k, i }: P & { k: number; i: number }): React.JSX.Element {
  const l = pointOf(def, k, i)?.label
  return (
    <Section title="Label Options">
      <TextField label="Text" wide value={l?.custom ?? ''} placeholder="Automatic" onCommit={(v) => set('Data label', (d) => patchPointLabel(d, k, i, { custom: v || undefined }))} />
      {l && <button className="btn" onClick={() => set('Data label', (d) => patchPoint(d, k, i, { label: undefined }))}>Reset label</button>}
    </Section>
  )
}

function TrendOptions({ def, data, set, k, j }: P & { k: number; j: number }): React.JSX.Element | null {
  const t = def.series[k]?.trendlines?.[j]
  if (!t) return null
  const change = (patch: Partial<Trendline>) => set('Trendline', (d) => patchSeries(d, k, { trendlines: d.series[k].trendlines!.map((x, n) => (n === j ? (clean({ ...x, ...patch }) as Trendline) : x)) }))
  const n = data?.series[k]?.values.length ?? 3, average = t.type === 'movingAverage'
  return (
    <Section title="Trendline Options">
      <Choice label="Type" value={t.type} options={(Object.keys(TREND_LABELS) as Trendline['type'][]).map((x) => [x, TREND_LABELS[x]] as const)} onPick={(type) => change({ type, order: type === 'polynomial' ? t.order ?? 2 : undefined, period: type === 'movingAverage' ? t.period ?? 2 : undefined, ...(type === 'movingAverage' ? { forward: undefined, backward: undefined, intercept: undefined, equation: undefined, r2: undefined } : type === 'logarithmic' || type === 'power' ? { intercept: undefined } : {}) })} />
      {t.type === 'polynomial' && <NumberField label="Order" value={t.order ?? 2} min={2} max={6} onCommit={(v) => change({ order: v && Math.round(v) })} />}
      {average && <NumberField label="Period" value={t.period ?? 2} min={2} max={Math.max(2, n - 1)} onCommit={(v) => change({ period: v && Math.round(v) })} />}
      <TextField label="Name" wide value={t.name ?? ''} placeholder="Automatic" onCommit={(v) => change({ name: v || undefined })} />
      {!average && (
        <>
          <NumberField label="Forecast forward" value={t.forward} auto="0" min={0} onCommit={(v) => change({ forward: v || undefined })} />
          <NumberField label="Forecast backward" value={t.backward} auto="0" min={0} onCommit={(v) => change({ backward: v || undefined })} />
          {t.type !== 'logarithmic' && t.type !== 'power' && <NumberField label="Set intercept" value={t.intercept} auto="Automatic" onCommit={(intercept) => change({ intercept })} />}
          <Check label="Display equation on chart" checked={!!t.equation} onChange={(v) => change({ equation: v || undefined })} />
          <Check label="Display R-squared value on chart" checked={!!t.r2} onChange={(v) => change({ r2: v || undefined })} />
        </>
      )}
      <button className="btn" onClick={() => { const cur = currentChart(); if (cur) set('Trendline', (d) => patchSeries(d, k, { trendlines: [...(d.series[k].trendlines ?? []), { type: 'linear' }] })) }}>Add another trendline</button>
    </Section>
  )
}
function ErrorOptions({ def, set, k, j }: P & { k: number; j: number }): React.JSX.Element | null {
  const bars = def.series[k]?.errorBars, b = bars?.[j]
  if (!b) return null
  const change = (patch: Partial<ErrorBars>) => set('Error bars', (d) => patchSeries(d, k, { errorBars: d.series[k].errorBars!.map((x, n) => (n === j ? (clean({ ...x, ...patch }) as ErrorBars) : x)) }))
  const kept = (t: string) => { const s = t.trim().replace(/^=/, ''), n = typedNumber(s); return Number.isFinite(n) ? String(n) : invariantFormula(s) }
  const amount = (t: string): string | void => { const s = kept(t); if (s && !parseSheetRange(s) && !/^\{[^{}]*\}$/.test(s) && !Number.isFinite(Number(s))) return `Type a range, a number or a list such as ${localFormula('{1,2,3}')}.` }
  const stored = (t: string) => { const s = kept(t); return !s ? undefined : Number.isFinite(Number(s)) ? `{${s}}` : s }
  const xy = def.type === 'scatter' || def.type === 'bubble', other = b.axis === 'x' ? 'y' : 'x'
  return (
    <Section title="Error Bar Options">
      <Choice label="Direction" value={b.show} options={[['both', 'Both'], ['minus', 'Minus'], ['plus', 'Plus']]} onPick={(show) => change({ show })} />
      <Choice label="End style" value={b.noCap ? 'none' : 'cap'} options={[['cap', 'Cap'], ['none', 'No cap']]} onPick={(v) => change({ noCap: v === 'none' || undefined })} />
      <Choice label="Error amount" value={b.type} options={[['fixed', 'Fixed value'], ['percent', 'Percentage'], ['stdDev', 'Standard deviation(s)'], ['stdErr', 'Standard error'], ['custom', 'Custom']]} onPick={(type) => change({ type, value: type === 'fixed' ? 1 : type === 'percent' ? 5 : type === 'stdDev' ? 1 : undefined, plus: type === 'custom' ? '{1}' : undefined, minus: type === 'custom' ? '{1}' : undefined })} />
      {(b.type === 'fixed' || b.type === 'percent' || b.type === 'stdDev') && <NumberField label={b.type === 'percent' ? 'Percentage' : b.type === 'fixed' ? 'Fixed value' : 'Deviations'} value={b.value ?? (b.type === 'percent' ? 5 : 1)} min={0} onCommit={(value) => change({ value })} />}
      {b.type === 'custom' && <TextField label="Positive value" mono value={localFormula(b.plus ?? '')} onCommit={(t) => amount(t) ?? change({ plus: stored(t) })} />}
      {b.type === 'custom' && <TextField label="Negative value" mono value={localFormula(b.minus ?? '')} onCommit={(t) => amount(t) ?? change({ minus: stored(t) })} />}
      {xy && bars!.length < 2 && <button className="btn" onClick={() => set('Error bars', (d) => patchSeries(d, k, { errorBars: [...d.series[k].errorBars!.map((x) => ({ ...x, axis: x.axis ?? ('y' as const) })), { ...b, axis: other }] }))}>Add {other.toUpperCase()} error bars</button>}
    </Section>
  )
}
function TableOptions({ def, set }: P): React.JSX.Element {
  const t = def.dataTable ?? {}, change = (patch: Partial<typeof t>) => set('Data table', (d) => ({ dataTable: { ...d.dataTable, ...patch } }))
  return (
    <Section title="Data Table Options">
      <Check label="Horizontal borders" checked={t.horizontal !== false} onChange={(v) => change({ horizontal: v })} />
      <Check label="Vertical borders" checked={t.vertical !== false} onChange={(v) => change({ vertical: v })} />
      <Check label="Outline" checked={t.outline !== false} onChange={(v) => change({ outline: v })} />
      <Check label="Show legend keys" checked={!!t.keys} onChange={(v) => change({ keys: v })} />
    </Section>
  )
}
