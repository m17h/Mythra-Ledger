/** Data > Queries & Connections: the queries of the workbook, and connections of its file that belong to none. */
import { useEffect, useState } from 'react'
import { countText } from '@core/format'
import { ChevronDown, Database, Ellipsis, FileText, Folder, Globe, Link2, RefreshCw, Table2, TriangleAlert, X } from 'lucide-react'
import * as core from '@core/commands'
import type { FileConnection } from '@core/io/queriesXml'
import type { QueryDef } from '@core/query'
import { docCall } from '../host/route'
import { errorText } from '../audit/parts'
import { focusGrid } from '../grid/controller'
import { openMenu } from '../menus/menus'
import { MOTION, motionState, usePresentValue } from '../motion/presence'
import { useDoc } from '../state/doc'
import { useUi, type MenuItem } from '../state/ui'
import { showSheet } from '../whatif/parts'
import { combineQueries, editQuery, newDraft, startEditor, usable } from './getData'
import { getDataMenu } from './getDataMenu'
import { cancelRefresh, connectionsOf, loadedQueries, queriesOf, refreshByHand, useQueries } from './queries'
import './getData.css'

const ICONS = { file: FileText, folder: Folder, web: Globe, sqlite: Database, workbook: Table2, query: Link2 }
const sep: MenuItem = { separator: true }

export function QueriesPane(): React.JSX.Element | null {
  const open = useQueries((s) => s.pane), shown = usePresentValue(open ? true : null, MOTION.base)
  if (!shown.value) return null
  return (
    <aside className="pv-pane gd-pane" data-motion="slide-right" data-state={motionState(shown.closing)} inert={shown.closing} aria-label="Queries and connections" onKeyDown={(e) => { e.stopPropagation(); if (e.key === 'Escape') { e.preventDefault(); focusGrid() } }}>
      <Body />
    </aside>
  )
}

const attempt = (work: () => unknown): void => void Promise.resolve().then(work).catch((e) => useUi.getState().showMessage('Mythra Ledger', errorText(e)))

function Body(): React.JSX.Element {
  const wb = useDoc((s) => s.workbook), running = useQueries((s) => s.running), [other, setOther] = useState<FileConnection[]>([])
  useDoc((s) => s.version)
  const list = queriesOf(wb), busy = Object.keys(running).length > 0
  useEffect(() => { let live = true; setOther([]); void connectionsOf(wb).then((c) => { if (live) setOther(c) }, () => {}); return () => { live = false } }, [wb])
  return (
    <>
      <div className="pv-pane-head"><span>Queries &amp; Connections</span><button className="icon-btn" aria-label="Close" title="Close" onClick={() => { useQueries.setState({ pane: false }); focusGrid() }}><X size={15} /></button></div>
      <div className="gd-tools">
        <button type="button" className="btn gd-menu" aria-haspopup="menu" onClick={(e) => { const r = e.currentTarget.getBoundingClientRect(); openMenu(r.left, r.bottom + 2, getDataMenu(), e.currentTarget) }}>Get Data <ChevronDown size={11} /></button>
        {busy ? <button type="button" className="btn gd-menu" onClick={cancelRefresh}><X size={13} /> Cancel</button> : <button type="button" className="btn gd-menu" disabled={!loadedQueries(wb).length} onClick={() => attempt(() => refreshByHand(loadedQueries(wb).map((q) => q.id)))}><RefreshCw size={13} /> Refresh All</button>}
      </div>
      <div className="gd-list">
        {!list.length && !other.length && <p className="muted">There are no queries in this workbook. Use Get Data to load a file, a folder or a web address into a table that can be refreshed.</p>}
        {list.map((q) => <Item key={q.id} q={q} />)}
        {other.length > 0 && <h4>Other connections</h4>}
        {other.map((c, i) => (
          <div key={i} className="gd-item-box" role="group" aria-label={c.name}>
            <div className="gd-item-head"><Database size={14} /><span className="gd-cut">{c.name}</span></div>
            <div className="muted small gd-cut" title={c.source}>{c.kind}: {c.source}</div>
            {c.description && <div className="muted small">{c.description}</div>}
            <div className="muted small">Made in Excel. It cannot be refreshed here, and is kept in the file.</div>
          </div>
        ))}
      </div>
    </>
  )
}

function Item({ q }: { q: QueryDef }): React.JSX.Element {
  const wb = useDoc((s) => s.workbook), run = useQueries((s) => s.running[q.id]), error = useQueries((s) => s.errors[q.id])
  const hit = core.queryTable(wb, q), only = q.excel?.why, Icon = ICONS[q.source.kind]
  const go = () => { if (hit) showSheet(hit.sheet.id, { start: hit.table.range.start, end: hit.table.range.start }); else if (!only) editQuery(q.id) }
  const remove = async () => {
    const b = await useUi.getState().showMessage('Delete Query', `Delete “${q.name}”?${hit ? ' Its table stays as a normal table.' : ''}`, ['Delete', 'Cancel'])
    if (b === 'Delete') await docCall(wb, 'cmd', 'deleteQuery', core.deleteQuery, [q.id])
  }
  const dialog = (type: 'loadQuery' | 'queryProperties' | 'queryText') => () => useUi.getState().openDialog({ type, id: q.id })
  const items = (): MenuItem[] => [
    { label: only ? 'View…' : 'Edit…', action: () => editQuery(q.id) }, { label: 'Refresh', action: () => attempt(() => refreshByHand([q.id])), disabled: !!only || !!run }, { label: 'Load To…', action: dialog('loadQuery'), disabled: !!only }, sep,
    { label: 'Duplicate', action: () => attempt(() => docCall(wb, 'cmd', 'duplicateQuery', core.duplicateQuery, [q.id])) }, { label: 'Reference', action: () => attempt(() => startEditor(newDraft(wb, q.name, { kind: 'query', id: q.id }))), disabled: !!only }, sep,
    { label: 'Append…', action: () => combineQueries('append', q.id), disabled: !!only || usable(wb).length < 2 }, { label: 'Merge…', action: () => combineQueries('join', q.id), disabled: !!only || usable(wb).length < 2 }, sep,
    { label: 'Show in Excel’s Language…', action: dialog('queryText') }, { label: 'Properties…', action: dialog('queryProperties') }, { label: 'Delete', action: () => attempt(remove) }
  ]
  const n = q.last, count = (x: number, one: string, many: string) => `${countText(x)} ${x === 1 ? one : many}`
  const state = run ? (run.writing ? 'Writing the table…' : run.of ? `Step ${run.step + 1} of ${run.of}…` : 'Reading…')
    : only ? 'Made in Excel; view only' : hit ? (n ? `${count(n.rows, 'row', 'rows')} loaded` : `Table ${hit.table.name}`) : 'Connection only'
  return (
    <div className="gd-item-box" role="group" aria-label={q.name} onContextMenu={(e) => { e.preventDefault(); openMenu(e.clientX, e.clientY, items()) }}>
      <div className="gd-item-head">
        <Icon size={14} />
        <button type="button" className="gd-name" title={hit ? 'Go to the table' : only ? q.name : 'Edit the query'} onClick={go} onDoubleClick={() => editQuery(q.id)}>{q.name}</button>
        {!only && <button type="button" className="icon-btn" aria-label={`Refresh ${q.name}`} title="Refresh" disabled={!!run} onClick={() => attempt(() => refreshByHand([q.id]))}><RefreshCw size={13} className={run ? 'gd-spin' : ''} /></button>}
        <button type="button" className="icon-btn" aria-label={`More for ${q.name}`} title="More" aria-haspopup="menu" onClick={(e) => { const r = e.currentTarget.getBoundingClientRect(); openMenu(r.left, r.bottom + 2, items(), e.currentTarget) }}><Ellipsis size={15} /></button>
      </div>
      <div className="muted small" role="status">{state}{!run && n?.errors ? <span className="gd-bad">, {count(n.errors, 'row', 'rows')} with errors</span> : null}</div>
      {q.description && <div className="muted small">{q.description}</div>}
      {error && <div className="gd-error small" role="alert"><TriangleAlert size={13} /> <span>{error}</span></div>}
    </div>
  )
}
