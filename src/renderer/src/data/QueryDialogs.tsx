/** The small dialogs of Get Data: address, range, where to load, when to refresh, and the text of a query. */
import { useMemo, useState } from 'react'
import { countText, momentText } from '@core/format'
import * as core from '@core/commands'
import { formatAddress, parseSheetRange } from '@core/model/address'
import { notInExcel, queryText } from '@core/io/queriesXml'
import { Field, Modal } from '../dialogs/Modal'
import { docCall } from '../host/route'
import { useDoc } from '../state/doc'
import { run } from '../commands/registry'
import { Check, Problem, usePicker, useTask } from '../whatif/parts'
import { fromAddress, openOwn, problemText, selectedRef } from './getData'
import { askAccess, loadTo, queriesOf } from './queries'
import { outsideOf } from './queryRun'

export function WebDialog(): React.JSX.Element {
  const [url, setUrl] = useState(''), task = useTask()
  return (
    <Modal title="From Web" width={480} onOk={() => task.go(() => fromAddress(url))}>
      <Field label="Address of a CSV or JSON file, a workbook, or a page with a table:"><input autoFocus value={url} placeholder="https://" spellCheck={false} onChange={(e) => setUrl(e.target.value)} /></Field>
      <p className="muted small">Only this address is asked for, without signing in. Nothing about you or this workbook is sent.</p>
      <Problem text={task.error} />
    </Modal>
  )
}

/** From Table/Range on cells that are no table yet: Excel makes them one. */
export function RangeDialog(): React.JSX.Element {
  const home = useDoc.getState().activeSheetId, wb = useDoc((s) => s.workbook), pick = usePicker(home)
  const [ref, setRef] = useState(selectedRef), [headers, setHeaders] = useState(true), task = useTask()
  const ok = () => task.go(async () => {
    const text = ref.trim().replace(/^=/, ''), p = parseSheetRange(text.replace(/\$/g, ''))
    if (!p) { await openOwn(text); return }
    const sheet = p.sheet ? wb.getSheetByName(p.sheet) : wb.getSheet(home)
    if (!sheet) throw new Error(`There is no sheet named “${p.sheet}”.`)
    const id = await docCall(wb, 'cmd', 'createTable', core.createTable, [sheet.id, p.range, { headers }])
    const t = wb.sheets.flatMap((s) => s.props.tables).find((x) => x.id === id)
    await openOwn(t?.name ?? text)
  })
  return (
    <Modal title="From Table/Range" modeless width={380} onOk={ok}>
      <Field label="Where is the data? A range, or the name of a table:"><input autoFocus {...pick(ref, setRef)} /></Field>
      <Check label="My table has headers" checked={headers} onChange={setHeaders} />
      <p className="muted small">A range is made a table first, so that new rows are taken along.</p>
      <Problem text={task.error} />
    </Modal>
  )
}

type Where = 'new' | 'here' | 'pivot' | 'only'
export function LoadDialog({ id }: { id: string }): React.JSX.Element | null {
  const wb = useDoc((s) => s.workbook), home = useDoc.getState().activeSheetId, q = queriesOf(wb).find((x) => x.id === id), had = q && core.queryTable(wb, q)
  const [where, setWhere] = useState<Where>('new'), sheet = wb.getSheet(home)!, pick = usePicker(home), task = useTask()
  const [at, setAt] = useState(() => formatAddress(useDoc.getState().selection.active))
  if (!q) return null
  const ok = () => task.go(async () => {
    if (where === 'only') { if (had) await docCall(wb, 'cmd', 'unloadQuery', core.unloadQuery, [id]); return task.close() }
    let target: core.LoadTarget = {}
    if (where === 'here') {
      const p = parseSheetRange(at.trim().replace(/^=|\$/g, '')), s = p?.sheet ? wb.getSheetByName(p.sheet) : sheet
      if (!p || !s) throw new Error('Type the cell where the table begins, such as A1 or Sheet2!B3.')
      target = { sheetId: s.id, ...p.range.start }
    }
    if (!await askAccess(wb, outsideOf(queriesOf(wb), [id]), `The query “${q.name}”`)) return
    try { await loadTo(id, target) } catch (e) { const t = problemText(e); if (t) throw new Error(t); return }
    task.close()
    if (where === 'pivot') setTimeout(() => run('insert.pivotTable'), 0)
  })
  const line = (v: Where, text: string) => <label className="check block"><input type="radio" name="where" checked={where === v} disabled={task.busy} onChange={() => setWhere(v)} /> {text}</label>
  return (
    <Modal title={`Load “${q.name}” To`} modeless width={380} onOk={ok} okLabel={task.busy ? 'Loading…' : 'OK'}>
      <div role="radiogroup" aria-label="Where to load">
        {line('new', 'A table on a new sheet')}
        {line('here', 'A table that begins at this cell:')}
        <div className="gd-indent"><input aria-label="Cell" disabled={where !== 'here'} {...pick(at, (v) => { setAt(v.split(':')[0]); setWhere('here') })} /></div>
        {line('pivot', 'A table on a new sheet, and a PivotTable made from it')}
        {line('only', 'Nowhere: keep only the connection')}
      </div>
      {had && <p className="muted small">The table this query has now is removed, with the columns you added to it.</p>}
      <Problem text={task.error} />
    </Modal>
  )
}

export function QueryPropertiesDialog({ id }: { id: string }): React.JSX.Element | null {
  const wb = useDoc((s) => s.workbook), q = queriesOf(wb).find((x) => x.id === id), task = useTask()
  const [name, setName] = useState(q?.name ?? ''), [about, setAbout] = useState(q?.description ?? ''), [open, setOpen] = useState(!!q?.refreshOnOpen), [on, setOn] = useState(!!q?.every), [every, setEvery] = useState(String(q?.every ?? 60))
  if (!q) return null
  const ok = () => task.go(async () => {
    const n = Number(every)
    if (on && (!Number.isInteger(n) || n < 1 || n > 32767)) throw new Error('Minutes have to be a whole number from 1 to 32,767.')
    const bad = core.validateQueryName(wb, name, id)
    if (bad) throw new Error(bad)
    await docCall(wb, 'cmd', 'setQueryProperties', core.setQueryProperties, [id, { name, description: about, refreshOnOpen: open, every: on ? n : undefined }])
    task.close()
  })
  const why = notInExcel(queriesOf(wb), q)
  return (
    <Modal title="Query Properties" width={440} onOk={ok}>
      <Field label="Name:"><input value={name} onChange={(e) => setName(e.target.value)} /></Field>
      <Field label="Description:"><textarea className="dlg-textarea" rows={2} value={about} onChange={(e) => setAbout(e.target.value)} /></Field>
      <Check label="Refresh when the workbook opens" checked={open} disabled={!!q.excel?.why} onChange={setOpen} />
      <div className="gd-row"><Check label="Refresh every" checked={on} disabled={!!q.excel?.why} onChange={setOn} /><input aria-label="Minutes" style={{ width: 64, flex: 'none' }} value={every} disabled={!on} onChange={(e) => setEvery(e.target.value)} /> minutes</div>
      <p className="muted small">A workbook refreshes by itself only on computers where someone allowed its sources with Enable Content.</p>
      {q.last && <p className="muted small">Last refreshed {momentText(new Date(q.last.at))}: {countText(q.last.rows)} rows.</p>}
      {why && <p className="muted small">Excel cannot refresh this query: {why} Its table is a normal table there.</p>}
      <Problem text={task.error} />
    </Modal>
  )
}

/** The query in Excel's language, for reading. */
export function QueryTextDialog({ id }: { id: string }): React.JSX.Element | null {
  const wb = useDoc((s) => s.workbook), q = queriesOf(wb).find((x) => x.id === id), text = useMemo(() => (q ? queryText(queriesOf(wb), q) : { m: '' }), [q, wb])
  if (!q) return null
  return (
    <Modal title={q.name} width={680} footer={<button type="button" className="btn left" disabled={!text.m} onClick={() => void navigator.clipboard.writeText(text.m)}>Copy</button>}>
      {q.excel?.why && <p>This query was made in Excel with steps that cannot be calculated here: {q.excel.why} It is kept as it is, and Excel can refresh it.</p>}
      {'why' in text && text.why ? <p>Excel has no counterpart for this query: {text.why} In Excel its table is a normal table.</p> : <textarea className="dlg-textarea mono gd-text" readOnly rows={18} spellCheck={false} value={text.m} aria-label="Query in Excel’s language" />}
    </Modal>
  )
}
