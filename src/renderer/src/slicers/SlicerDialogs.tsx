/** Insert Slicers / Timelines, Slicer Settings, Report Connections and Filter Connections. */
import { useState } from 'react'
import { findTable } from '@core/model/tables'
import { slicerCaches, slicerTitle } from '@core/slicers/state'
import type { SlicerTarget } from '@core/commands'
import type { SlicerCache, SlicerView } from '@core/slicers/types'
import type { ShapeDef } from '@core/shapes/types'
import { errorText } from '../audit/parts'
import { tryPivot } from '../analysis/pivotCalls'
import { closeDialog, Field, Modal } from '../dialogs/Modal'
import { cmd } from '../host/cmd'
import { docCall } from '../host/route'
import { useDocValue } from '../host/useDocValue'
import { useDoc } from '../state/doc'
import { addSlicer } from './slicerActions'
import './slicers.css'

export function InsertSlicersDialog({ target, timeline, field }: { target: SlicerTarget & { sheetId: string }; timeline: boolean; field?: string }): React.JSX.Element {
  const wb = useDoc((s) => s.workbook), title = timeline ? 'Insert Timelines' : 'Insert Slicers'
  const { value: fields, pending } = useDocValue<{ name: string; date: boolean }[]>(() => {
    if ('table' in target) return findTable(wb, target.table)?.table.columns.map((c) => ({ name: c.name, date: false })) ?? []
    const at = cmd.findPivot(wb, target.pivot)
    return at ? docCall(wb, 'cmd', 'sliceableFields', cmd.sliceableFields, [at.pivot], true) : []
  }, [wb], [])
  const [on, setOn] = useState<ReadonlySet<string>>(() => new Set(field ? [field] : [])), list = timeline ? fields.filter((f) => f.date) : fields
  const ok = (): boolean => { void addSlicer(target, list.filter((f) => on.has(f.name)).map((f) => f.name), timeline).then((done) => { if (done) closeDialog() }); return false }
  if (!list.length) return (
    <Modal title={title}><p role="status">{pending ? 'Loading…' : timeline ? 'None of the fields of this PivotTable holds only dates. A timeline needs a field with dates that are formatted as dates.' : 'There are no fields to filter here.'}</p></Modal>
  )
  return (
    <Modal title={title} width={320} footer={<><button className="btn primary" disabled={!on.size} onClick={ok}>OK</button><button className="btn" onClick={closeDialog}>Cancel</button></>} onOk={ok}>
      <div className="slicer-fields" role="group" aria-label="Fields">
        {list.map((f, i) => <label key={f.name}><input type="checkbox" autoFocus={!i} checked={on.has(f.name)} onChange={() => { const next = new Set(on); if (!next.delete(f.name)) next.add(f.name); setOn(next) }} /> {f.name}</label>)}
      </div>
    </Modal>
  )
}

const useSlicer = (sheetId: string, id: string): { shape: ShapeDef; view: SlicerView; cache: SlicerCache } | null => {
  const wb = useDoc((s) => s.workbook), shape = wb.getSheet(sheetId)?.props.shapes?.find((x) => x.id === id), cache = slicerCaches(wb).find((c) => c.id === shape?.slicer?.cache)
  return shape?.slicer && cache ? { shape, view: shape.slicer, cache } : null
}

export function SlicerSettingsDialog({ sheetId, id }: { sheetId: string; id: string }): React.JSX.Element {
  const s = useSlicer(sheetId, id)
  return s ? <Settings sheetId={sheetId} {...s} /> : <Modal title="Slicer Settings"><p role="status">This slicer is no longer there.</p></Modal>
}
function Settings({ sheetId, shape, view, cache }: { sheetId: string; shape: ShapeDef; view: SlicerView; cache: SlicerCache }): React.JSX.Element {
  const wb = useDoc((s) => s.workbook), line = cache.kind === 'timeline', source = slicerTitle(wb, cache), what = line ? 'Timeline' : 'Slicer'
  const [name, setName] = useState(view.name ?? shape.name ?? ''), [caption, setCaption] = useState(view.caption ?? source), [header, setHeader] = useState(view.header !== false)
  const [desc, setDesc] = useState(!!cache.descending), [lists, setLists] = useState(cache.customLists !== false), [noData, setNoData] = useState<string>(cache.noData ?? 'last'), [deleted, setDeleted] = useState(cache.showDeleted !== false), [error, setError] = useState('')
  const hide = noData === 'hide', mark = noData === 'last' || noData === 'inPlace'
  const ok = (): boolean | void => {
    try {
      cmd.setSlicerSettings(wb, sheetId, shape.id, line ? {} : { descending: desc || undefined, customLists: lists ? undefined : false, noData: noData === 'last' ? undefined : (noData as SlicerCache['noData']), ...(cache.pivots ? { showDeleted: deleted ? undefined : false } : {}) },
        { objectName: name, caption: caption === source ? undefined : caption, header: header ? undefined : false }, { label: `${what} Settings` })
    } catch (e) { setError(errorText(e)); return false }
  }
  const box = (label: string, on: boolean, set: (v: boolean) => void, off = false) => <label className="check"><input type="checkbox" checked={on} disabled={off} onChange={(e) => set(e.target.checked)} /> {label}</label>
  return (
    <Modal title={`${what} Settings`} width={430} onOk={ok}>
      <p className="muted">Source name: {source}<br />Name to use in formulas: {cache.name}</p>
      <Field label="Name:"><input value={name} autoFocus aria-label="Name" onChange={(e) => setName(e.target.value)} /></Field>
      {box('Display header', header, setHeader)}
      <Field label="Caption:"><input value={caption} disabled={!header} aria-label="Caption" onChange={(e) => setCaption(e.target.value)} /></Field>
      {!line && (
        <>
          <fieldset className="box"><legend>Item Sorting and Filtering</legend>
            <label className="check"><input type="radio" name="order" checked={!desc} onChange={() => setDesc(false)} /> Ascending (A to Z)</label>
            <label className="check"><input type="radio" name="order" checked={desc} onChange={() => setDesc(true)} /> Descending (Z to A)</label>
            {box('Use Custom Lists when sorting', lists, setLists)}
          </fieldset>
          <fieldset className="box"><legend>Items with no data</legend>
            {box('Hide items with no data', hide, (v) => setNoData(v ? 'hide' : 'last'))}
            {box('Visually indicate items with no data', mark, (v) => setNoData(v ? 'last' : 'plain'), hide)}
            {box('Show items with no data last', noData === 'last', (v) => setNoData(v ? 'last' : 'inPlace'), !mark)}
            {box('Show items deleted from the data source', !!cache.pivots && deleted, setDeleted, !cache.pivots || hide)}
          </fieldset>
        </>
      )}
      {error && <p role="alert" className="error-text">{error}</p>}
    </Modal>
  )
}

/** Which PivotTables a slicer filters. */
export function ConnectionsDialog({ sheetId, id }: { sheetId: string; id: string }): React.JSX.Element {
  const s = useSlicer(sheetId, id)
  return s?.cache.pivots ? <Connections cache={s.cache} name={s.view.caption ?? s.cache.field ?? ''} /> : <Modal title="Report Connections"><p role="status">This slicer is no longer there.</p></Modal>
}
function Connections({ cache, name }: { cache: SlicerCache; name: string }): React.JSX.Element {
  const wb = useDoc((s) => s.workbook), { value: list, pending } = useDocValue(() => docCall(wb, 'cmd', 'slicerConnections', cmd.slicerConnections, [cache.id], true), [wb, cache], [])
  const [picked, setPicked] = useState<ReadonlySet<string> | null>(null), on = picked ?? new Set(list.filter((x) => x.on).map((x) => x.id))
  const ok = () => { void tryPivot((force) => docCall(wb, 'cmd', 'connectSlicer', cmd.connectSlicer, [cache.id, [...on], { force }])) }
  return (
    <Modal title={`Report Connections (${name})`} width={400} onOk={list.length ? ok : undefined}>
      <p className="muted">PivotTables with the same data that this {cache.kind} filters:</p>
      {!list.length ? <p role="status">{pending ? 'Loading…' : 'There are no PivotTables with this field.'}</p> : (
        <div className="slicer-fields" role="group" aria-label="PivotTables">
          {list.map((x, i) => <label key={x.id}><input type="checkbox" autoFocus={!i} checked={on.has(x.id)} onChange={() => { const next = new Set(on); if (!next.delete(x.id)) next.add(x.id); setPicked(next) }} /> {x.name} <span className="where">{x.sheet}</span></label>)}
        </div>
      )}
    </Modal>
  )
}

/** Which slicers and timelines filter a PivotTable. */
export function PivotConnectionsDialog({ pivotId }: { pivotId: string }): React.JSX.Element {
  const wb = useDoc((s) => s.workbook), title = 'Filter Connections'
  const { value: list, pending } = useDocValue(() => docCall(wb, 'cmd', 'pivotSlicers', cmd.pivotSlicers, [pivotId], true), [wb, pivotId], [])
  const [picked, setPicked] = useState<ReadonlySet<string> | null>(null), on = picked ?? new Set(list.filter((x) => x.on).map((x) => x.id))
  const ok = () => { void tryPivot((force) => docCall(wb, 'cmd', 'connectPivot', cmd.connectPivot, [pivotId, [...on], { force }])) }
  return (
    <Modal title={title} width={400} onOk={list.length ? ok : undefined}>
      {!list.length ? <p role="status">{pending ? 'Loading…' : 'There are no slicers or timelines for the data of this PivotTable. Insert one first.'}</p> : <>
        <p className="muted">Slicers and timelines that filter this PivotTable:</p>
        <div className="slicer-fields" role="group" aria-label="Filters">
          {list.map((x, i) => <label key={x.id}><input type="checkbox" autoFocus={!i} checked={on.has(x.id)} onChange={() => { const next = new Set(on); if (!next.delete(x.id)) next.add(x.id); setPicked(next) }} /> {x.caption} <span className="where">{x.kind === 'timeline' ? 'Timeline' : 'Slicer'}, {x.sheet}</span></label>)}
        </div>
      </>}
    </Modal>
  )
}
