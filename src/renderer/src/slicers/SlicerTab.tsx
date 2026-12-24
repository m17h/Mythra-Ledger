/** The Slicer and Timeline tabs, and what the Insert tab has for them. */
import { boxNumber } from '@core/commands/boxText'
import { useEffect, useMemo, useState } from 'react'
import { CalendarClock, Filter, LayoutGrid, Link2, ListFilter, Palette, Settings2, SlidersHorizontal } from 'lucide-react'
import { slicerHtml } from '@core/slicers/render'
import { DEFAULT_SLICER_STYLE, DEFAULT_TIMELINE_STYLE, SLICER_STYLES, styleLabel, TIMELINE_STYLES } from '@core/slicers/looks'
import { slicerTitle, type SlicerData } from '@core/slicers/state'
import { SLICER_ROW, type SlicerView } from '@core/slicers/types'
import { run } from '../commands/registry'
import { focusGrid } from '../grid/controller'
import { cmd } from '../host/cmd'
import { ArrangeGroup, SizeGroup } from '../objects/ShapeTabs'
import { useSelectedObjects } from '../objects/state'
import { useDoc } from '../state/doc'
import { GalleryButton } from '../tables/TableTab'
import { AdaptiveGroup as RGroup } from '../toolbar/AdaptiveRibbon'
import { RButton, RStack } from '../toolbar/controls'
import { report } from '../analysis/pivotCalls'
import { changeView, selectedSlicers, useSlicerUi } from './slicerActions'
import './slicers.css'

/** Insert › Filters. */
export function FiltersGroup(): React.JSX.Element {
  return (
    <RGroup label="Filters" icon={ListFilter} compact>
      <RStack>
        <RButton icon={Filter} label="Slicer" command="insert.slicer" showLabel title="Slicer: buttons that filter a table or PivotTable" />
        <RButton icon={CalendarClock} label="Timeline" command="insert.timeline" showLabel title="Timeline: filter the dates of a PivotTable by dragging" />
      </RStack>
    </RGroup>
  )
}

const day = (n: number) => 45292 + n
const SAMPLE: SlicerData = { title: 'Slicer', filtered: true, items: [['A', true, true], ['B', false, true], ['C', true, false], ['D', false, false]].map(([t, on, data]) => ({ label: t as string, text: t as string, on: !!on, data: !!data })) }
const LINE_SAMPLE: SlicerData = { title: 'Line', filtered: true, items: [], line: { min: day(0), max: day(365), from: day(0), to: day(90) } }
/** A style as a small picture. */
function Thumb({ name, line }: { name: string; line: boolean }): React.JSX.Element {
  const theme = useDoc((s) => s.workbook.theme.colors), styles = useDoc((s) => s.workbook.props.slicerStyles)
  const html = useMemo(() => {
    const view: SlicerView = { cache: '', style: name, ...(line ? { level: 'quarters', levelLabel: false } : { rowHeight: 20 }) }
    return slicerHtml(line ? 'timeline' : 'slicer', view, line ? LINE_SAMPLE : SAMPLE, 140, 118, { theme, styles })
  }, [name, line, theme, styles])
  return <span className="slicer-thumb" aria-hidden="true"><span style={{ position: 'absolute', left: 0, top: 0, width: 140, height: 118, transform: 'scale(.4)', transformOrigin: '0 0' }} dangerouslySetInnerHTML={{ __html: html }} /></span>
}

function TextBox({ label, value, disabled, onCommit }: { label: string; value: string; disabled?: boolean; onCommit: (v: string) => void }): React.JSX.Element {
  const [text, setText] = useState(value)
  useEffect(() => setText(value), [value])
  const commit = () => { if (text !== value) onCommit(text) }
  return <input className="tbl-name" aria-label={label} title={label} value={text} disabled={disabled} spellCheck={false} onFocus={(e) => e.currentTarget.select()} onChange={(e) => setText(e.target.value)} onBlur={commit}
    onKeyDown={(e) => { e.stopPropagation(); if (e.key === 'Enter') { e.preventDefault(); commit(); focusGrid() } else if (e.key === 'Escape') { setText(value); focusGrid() } }} />
}
const cmOf = (px: number) => Math.round((px / 96) * 2.54 * 100) / 100
function Num({ label, value, unit = '', min, onCommit }: { label: string; value: number; unit?: string; min: number; onCommit: (n: number) => void }): React.JSX.Element {
  const shown = `${boxNumber(value)}${unit}`, [text, setText] = useState(shown)
  useEffect(() => setText(shown), [shown])
  const commit = () => { const n = Number(text.replace(/cm/i, '').replace(',', '.').trim()); if (n >= min && n !== value) onCommit(n); else setText(shown) }
  return <><label>{label}</label><input aria-label={label} value={text} onChange={(e) => setText(e.target.value)} onBlur={commit} onKeyDown={(e) => { e.stopPropagation(); if (e.key === 'Enter') { commit(); focusGrid() } else if (e.key === 'Escape') { setText(shown); focusGrid() } }} /></>
}

export function SlicerTab(): React.JSX.Element | null {
  useSelectedObjects()
  const multi = useSlicerUi((s) => s.multi), wb = useDoc((s) => s.workbook), all = selectedSlicers(), s = all?.at(-1)
  if (!all || !s) return null
  const v = s.shape.slicer, line = !!v.level, title = s.cache ? slicerTitle(wb, s.cache) : '', single = all.length === 1
  const base = line ? TIMELINE_STYLES : SLICER_STYLES, own = (wb.props.slicerStyles ?? []).filter((x) => x.kind === (line ? 'timeline' : 'slicer')).map((x) => x.name)
  const groups = [...(own.length ? [{ label: 'Custom', names: own }] : []), ...base.map((g) => ({ label: g.group, names: g.names }))]
  const check = (label: string, key: 'header' | 'scrollbar' | 'selectionLabel' | 'levelLabel') => (
    <label className="rb-check"><input type="checkbox" checked={v[key] !== false} onChange={() => { changeView({ [key]: v[key] === false ? undefined : false }, 'Show options'); focusGrid() }} /> {label}</label>
  )
  const what = line ? 'Timeline' : 'Slicer'
  return (
    <>
      <RGroup label={what} icon={line ? CalendarClock : Filter}>
        <RStack>
          <span className="tbl-name-label">{what} Caption:</span>
          <TextBox label={`${what} Caption`} value={v.caption ?? title} disabled={!single} onCommit={(t) => changeView({ caption: t === title ? undefined : t }, 'Slicer caption')} />
          <RButton icon={Settings2} label={`${what} Settings`} command="slicer.settings" showLabel />
        </RStack>
        <RStack>
          {!line && <RButton icon={ListFilter} label="Multi-Select" command="slicer.multi" active={single && multi.has(s.shape.id)} showLabel title="Multi-Select (Alt+S): each click adds or takes away an item" />}
          <RButton icon={Filter} label="Clear Filter" command="slicer.clear" showLabel title="Clear Filter (Alt+C)" />
          <RButton icon={Link2} label="Report Connections" command="slicer.connections" showLabel title="Report Connections: the PivotTables this filters" />
        </RStack>
      </RGroup>
      <RGroup label={`${what} Styles`} icon={Palette}>
        <GalleryButton label={`${what} Styles`} title={`${what} styles`} large groups={groups} current={v.style ?? (line ? DEFAULT_TIMELINE_STYLE : DEFAULT_SLICER_STYLE)} nameOf={styleLabel} thumb={(n) => <Thumb name={n} line={line} />} clear="Reset to the default style" onPick={(n) => run('slicer.style', n ?? '')} />
      </RGroup>
      {line ? (
        <RGroup label="Show" icon={SlidersHorizontal}>
          <RStack>{check('Header', 'header')}{check('Scrollbar', 'scrollbar')}</RStack>
          <RStack>{check('Selection Label', 'selectionLabel')}{check('Time Level', 'levelLabel')}</RStack>
        </RGroup>
      ) : (
        <RGroup label="Buttons" icon={LayoutGrid} compact>
          <div className="slicer-num">
            <Num label="Columns" value={v.columns ?? 1} min={1} onCommit={(n) => changeView({ columns: Math.round(n) === 1 ? undefined : Math.round(n) }, 'Slicer columns')} />
            <Num label="Height" value={cmOf(v.rowHeight ?? SLICER_ROW)} unit=" cm" min={0.1} onCommit={(n) => changeView({ rowHeight: Math.round((n / 2.54) * 96 * 100) / 100 }, 'Button height')} />
            <ButtonWidth all={all} />
          </div>
        </RGroup>
      )}
      <ArrangeGroup chart />
      <SizeGroup />
    </>
  )
}
/** The width of a button: changing it makes the slicer as wide as its columns need. */
function ButtonWidth({ all }: { all: NonNullable<ReturnType<typeof selectedSlicers>> }): React.JSX.Element {
  const s = all[all.length - 1], cols = s.shape.slicer.columns ?? 1, wb = useDoc((x) => x.workbook), w = cmd.objectSize(wb, s.sheetId, s.shape.id)?.w ?? 0
  const now = cmOf(Math.max(1, (w - 14 - 2 * (cols - 1)) / cols))
  return <Num label="Width" value={now} unit=" cm" min={0.1} onCommit={(n) => {
    try { cmd.setButtonWidth(wb, s.sheetId, all.map((x) => x.shape.id), (n / 2.54) * 96, { label: 'Button width' }) } catch (e) { report(e) }
  }} />
}
