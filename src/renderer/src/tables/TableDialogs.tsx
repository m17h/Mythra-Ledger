/**
 * Create Table, Resize Table, Remove Duplicates, Group / Ungroup, Outline settings and Subtotal.
 */
import { useMemo, useState } from 'react'
import { colToLetters, formatRange, parseSheetRange, quoteSheetName, type RangeAddress } from '@core/model/address'
import { SUBTOTAL_FUNCTIONS } from '@core/commands'
import { findTable } from '@core/model/tables'
import { cmd } from '../host/cmd'
import { docOp, docQuery } from '../host/route'
import { useDocValue } from '../host/useDocValue'
import type { CreateTableArg, DuplicatesSetup, RemoveDuplicatesArg, SubtotalSetup } from '../host/tableOps'
import type { OpResult } from '../host/docOps'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { Field, Modal, closeDialog } from '../dialogs/Modal'
import { applyGroup, attempt } from './tableActions'
import './tables.css'

const absolute = (r: RangeAddress) => '=' + formatRange(r).replace(/([A-Z]+)(\d+)/g, '$$$1$$$2')
const activeSheet = () => { const d = useDoc.getState(); return d.workbook.getSheet(d.activeSheetId) ?? d.workbook.sheets[0] }

/** The range typed in a dialog, on the active sheet. */
function parseOnSheet(text: string): RangeAddress | null {
  const p = parseSheetRange(text.trim().replace(/^=/, '').replace(/\$/g, ''))
  if (!p) return null
  const s = activeSheet()
  return !p.sheet || p.sheet.toLowerCase() === s.name.toLowerCase() ? p.range : null
}

const errorText = (e: unknown) => (e instanceof Error ? e.message : String(e))

/** Run a document op for a dialog: on success the dialog closes, a refusal is shown inside it. */
async function runOp(name: string, arg: unknown, setError: (m: string) => void): Promise<OpResult | null> {
  try {
    const r = await docOp(name, arg)
    if (r.message) { setError(r.message); return null }
    if (r.selection) useDoc.getState().setSelection(r.selection)
    closeDialog()
    return r
  } catch (e) {
    setError(errorText(e))
    return null
  }
}

export function CreateTableDialog({ styleName }: { styleName?: string }): React.JSX.Element {
  const { value: setup, pending } = useDocValue<{ region: RangeAddress; header: boolean } | null>(() => docQuery('tableSetup'), [], null)
  if (pending || !setup) return <Modal title="Create Table"><p>Loading…</p></Modal>
  return <CreateTableBody setup={setup} styleName={styleName} />
}

function CreateTableBody({ setup, styleName }: { setup: { region: RangeAddress; header: boolean }; styleName?: string }): React.JSX.Element {
  const [text, setText] = useState(() => absolute(setup.region))
  const [headers, setHeaders] = useState(setup.header)
  const [error, setError] = useState('')
  const ok = () => {
    const range = parseOnSheet(text)
    if (!range) return void setError('Enter a range on this sheet, such as $A$1:$D$20.')
    const arg: CreateTableArg = { range, headers, styleName }
    void runOp('createTable', arg, setError).then((r) => { if (r) useUi.getState().set({ ribbonTab: 'tableDesign' }) })
  }
  return (
    <Modal title="Create Table" width={340} onOk={() => { ok(); return false }}>
      <Field label="Where is the data for your table?">
        <input value={text} onChange={(e) => { setText(e.target.value); setError('') }} spellCheck={false} aria-invalid={!!error} />
      </Field>
      <label className="check block"><input type="checkbox" checked={headers} onChange={(e) => setHeaders(e.target.checked)} /> My table has headers</label>
      {error && <div className="error-text" role="alert">{error}</div>}
    </Modal>
  )
}

export function ResizeTableDialog({ tableId }: { tableId: string }): React.JSX.Element {
  const wb = useDoc.getState().workbook
  const hit = findTable(wb, tableId)
  const [text, setText] = useState(() => (hit ? absolute(hit.table.range) : ''))
  const [error, setError] = useState('')
  if (!hit) return <Modal title="Resize Table"><p>That table no longer exists.</p></Modal>
  const ok = (): boolean => {
    const range = parseOnSheet(text)
    if (!range) { setError('Enter a range on this sheet.'); return false }
    try {
      cmd.resizeTable(wb, tableId, range)
      return true
    } catch (e) {
      setError(errorText(e))
      return false
    }
  }
  return (
    <Modal title="Resize Table" width={360} onOk={ok}>
      <Field label="Select the new data range for your table:">
        <input value={text} onChange={(e) => { setText(e.target.value); setError('') }} spellCheck={false} aria-invalid={!!error} />
      </Field>
      <p className="muted small">The headers must remain in the same row, and the resulting table range must overlap the original table range.</p>
      {error && <div className="error-text" role="alert">{error}</div>}
    </Modal>
  )
}

const labelsOf = (region: RangeAddress, headers: unknown[], hasHeader: boolean) =>
  Array.from({ length: region.end.col - region.start.col + 1 }, (_, i) => {
    const h = headers[i]
    return { col: region.start.col + i, label: hasHeader && h !== null && h !== undefined && h !== '' ? String(h) : `Column ${colToLetters(region.start.col + i)}` }
  })

export function RemoveDuplicatesDialog(): React.JSX.Element {
  const { value: setup, pending } = useDocValue<DuplicatesSetup | null>(() => docQuery('duplicatesSetup'), [], null)
  if (pending || !setup) return <Modal title="Remove Duplicates"><p>Loading…</p></Modal>
  if (!setup.region) return <Modal title="Remove Duplicates"><p>Select a cell in a list of data first.</p></Modal>
  return <RemoveDuplicatesBody setup={setup} region={setup.region} />
}

function RemoveDuplicatesBody({ setup, region }: { setup: DuplicatesSetup; region: RangeAddress }): React.JSX.Element {
  const [header, setHeader] = useState(setup.header)
  const cols = useMemo(() => labelsOf(region, setup.headers, header), [region, setup, header])
  const [picked, setPicked] = useState(() => new Set(cols.map((c) => c.col)))
  const toggle = (c: number) => setPicked((s) => { const n = new Set(s); if (!n.delete(c)) n.add(c); return n })
  return (
    <Modal
      title="Remove Duplicates"
      width={400}
      onOk={() => {
        if (!picked.size) return false
        const arg: RemoveDuplicatesArg = { columns: [...picked].sort((a, b) => a - b), header }
        closeDialog()
        attempt(async () => {
          const r = await docOp('removeDuplicates', arg)
          if (r.message) void useUi.getState().showMessage('Mythra Ledger', r.message)
        })
        return false
      }}
    >
      <p>To delete duplicate values, select one or more columns that contain duplicates.</p>
      <div className="row gap">
        <button className="btn" onClick={() => setPicked(new Set(cols.map((c) => c.col)))}>Select All</button>
        <button className="btn" onClick={() => setPicked(new Set())}>Unselect All</button>
        <span className="flex" />
        <label className="check"><input type="checkbox" checked={header} disabled={!!setup.table} onChange={(e) => setHeader(e.target.checked)} /> My data has headers</label>
      </div>
      <div className="list-box tbl-list" role="group" aria-label="Columns">
        {cols.map((c) => <label key={c.col} className="check block"><input type="checkbox" checked={picked.has(c.col)} onChange={() => toggle(c.col)} /> {c.label}</label>)}
      </div>
      <div className="muted small">{setup.table ? `Table: ${setup.table}` : `Range: ${formatRange(region)}`}{picked.size ? '' : ' · Select at least one column.'}</div>
    </Modal>
  )
}

export function GroupDialog({ ungroup }: { ungroup: boolean }): React.JSX.Element {
  const [axis, setAxis] = useState<'row' | 'col'>('row')
  return (
    <Modal title={ungroup ? 'Ungroup' : 'Group'} width={240} onOk={() => applyGroup(axis, ungroup)}>
      <label className="check block"><input type="radio" name="grp" checked={axis === 'row'} onChange={() => setAxis('row')} /> Rows</label>
      <label className="check block"><input type="radio" name="grp" checked={axis === 'col'} onChange={() => setAxis('col')} /> Columns</label>
    </Modal>
  )
}

export function OutlineSettingsDialog(): React.JSX.Element {
  const sheet = activeSheet()
  const [below, setBelow] = useState(!sheet.props.summaryAbove)
  const [right, setRight] = useState(!sheet.props.summaryLeft)
  const save = () => {
    if (below === !sheet.props.summaryAbove && right === !sheet.props.summaryLeft) return
    cmd.setOutlineSettings(useDoc.getState().workbook, sheet.id, { summaryAbove: !below, summaryLeft: !right })
  }
  return (
    <Modal title="Settings" width={320} onOk={save} footer={<button className="btn" onClick={() => { save(); closeDialog(); attempt(() => cmd.autoOutline(useDoc.getState().workbook, sheet.id)) }}>Create</button>}>
      <div className="field-label">Direction</div>
      <label className="check block"><input type="checkbox" checked={below} onChange={(e) => setBelow(e.target.checked)} /> Summary rows below detail</label>
      <label className="check block"><input type="checkbox" checked={right} onChange={(e) => setRight(e.target.checked)} /> Summary columns to right of detail</label>
    </Modal>
  )
}

export function SubtotalDialog(): React.JSX.Element {
  const { value: setup, pending } = useDocValue<SubtotalSetup | null>(() => docQuery('subtotalSetup'), [], null)
  if (pending || !setup) return <Modal title="Subtotal"><p>Loading…</p></Modal>
  if (!setup.region) return (
    <Modal title="Subtotal">
      <p>{setup.table ? `Subtotals cannot be added to the table “${setup.table}”. Convert it to a range first (Table Design > Convert to Range).` : 'Select a cell in a list with a header row and at least one row of data.'}</p>
    </Modal>
  )
  return <SubtotalBody setup={setup} region={setup.region} />
}

function SubtotalBody({ setup, region }: { setup: SubtotalSetup; region: RangeAddress }): React.JSX.Element {
  const cols = useMemo(() => labelsOf(region, setup.headers, true), [region, setup])
  const active = useDoc.getState().selection.active.col
  const firstText = setup.numeric.findIndex((n) => !n)
  const [groupBy, setGroupBy] = useState(() => (active >= region.start.col && active <= region.end.col && !setup.numeric[active - region.start.col] ? active : region.start.col + Math.max(0, firstText)))
  // Excel proposes the last numeric column.
  const [picked, setPicked] = useState(() => new Set([region.start.col + Math.max(setup.numeric.lastIndexOf(true), 0)]))
  const [fn, setFn] = useState(() => (setup.numeric.some(Boolean) ? 'sum' : 'count'))
  const [replace, setReplace] = useState(true)
  const [pageBreaks, setPageBreaks] = useState(false)
  const [below, setBelow] = useState(true)
  const [error, setError] = useState('')
  const toggle = (c: number) => setPicked((s) => { const n = new Set(s); if (!n.delete(c)) n.add(c); return n })
  const ok = () => {
    if (!picked.size) return setError('Choose at least one column to add a subtotal to.')
    void runOp('addSubtotals', { range: region, options: { groupBy, fn, columns: [...picked].sort((a, b) => a - b), replace, pageBreaks, summaryBelow: below } }, setError)
  }
  return (
    <Modal title="Subtotal" width={340} onOk={() => { ok(); return false }} footer={<button className="btn" disabled={!setup.hasSubtotals} onClick={() => void runOp('removeSubtotals', region, setError)}>Remove All</button>}>
      <Field label="At each change in:">
        <select value={groupBy} onChange={(e) => setGroupBy(+e.target.value)}>{cols.map((c) => <option key={c.col} value={c.col}>{c.label}</option>)}</select>
      </Field>
      <Field label="Use function:">
        <select value={fn} onChange={(e) => setFn(e.target.value)}>{SUBTOTAL_FUNCTIONS.map((f) => <option key={f.id} value={f.id}>{f.label}</option>)}</select>
      </Field>
      <div className="field-label">Add subtotal to:</div>
      <div className="list-box tbl-list" role="group" aria-label="Add subtotal to">
        {cols.map((c) => <label key={c.col} className="check block"><input type="checkbox" checked={picked.has(c.col)} onChange={() => toggle(c.col)} /> {c.label}</label>)}
      </div>
      <label className="check block"><input type="checkbox" checked={replace} onChange={(e) => setReplace(e.target.checked)} /> Replace current subtotals</label>
      <label className="check block"><input type="checkbox" checked={pageBreaks} onChange={(e) => setPageBreaks(e.target.checked)} /> Page break between groups</label>
      <label className="check block"><input type="checkbox" checked={below} onChange={(e) => setBelow(e.target.checked)} /> Summary below data</label>
      <div className="muted small">Range: {quoteSheetName(activeSheet().name)}!{formatRange(region)}</div>
      {error && <div className="error-text" role="alert">{error}</div>}
    </Modal>
  )
}
