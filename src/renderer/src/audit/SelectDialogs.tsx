/** Go To, Go To Special and Paste Special. */
import { useState } from 'react'
import { PASTE_WHAT, pasteWritesContents, type GoToKind, type GoToTypes, type PasteOperation, type PasteWhat } from '@core/commands'
import { goToReference } from '../commands/actions'
import { pasteClipboard, pasteInternal } from '../clipboard/clipboard'
import { Field, Modal, closeDialog } from '../dialogs/Modal'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { goToSpecial } from './auditActions'
import { errorText } from './parts'

export function GoToDialog(): React.JSX.Element {
  const names = useDoc((s) => s.workbook.names)
  const sheetId = useDoc((s) => s.activeSheetId)
  const [ref, setRef] = useState('')
  const [err, setErr] = useState('')
  const usable = names.filter((n) => !n.hidden).filter((n) => !n.scopeSheetId || n.scopeSheetId === sheetId)
  return (
    <Modal
      title="Go To"
      footer={<button className="btn" style={{ marginRight: 'auto' }} onClick={() => useUi.getState().openDialog({ type: 'goToSpecial' })}>Special…</button>}
      onOk={() => {
        if (goToReference(ref)) return true
        setErr('Reference isn’t valid.')
        return false
      }}
    >
      <div className="list-box" style={{ height: 140 }}>
        {usable.length === 0 && <div className="list-item muted">No defined names</div>}
        {usable.map((n) => (
          <div key={n.name + (n.scopeSheetId ?? '')} className={`list-item ${ref === n.name ? 'active' : ''}`} onClick={() => setRef(n.name)} onDoubleClick={() => goToReference(n.name) && closeDialog()}>
            {n.name}
          </div>
        ))}
      </div>
      <Field label="Reference:">
        <input autoFocus value={ref} onChange={(e) => setRef(e.target.value)} placeholder="e.g. B12, Sheet2!A1:C5, or a name" />
      </Field>
      {err && <div className="error-text">{err}</div>}
    </Modal>
  )
}

const LEFT: [GoToKind, string][] = [
  ['notes', 'Notes'], ['constants', 'Constants'], ['formulas', 'Formulas'], ['blanks', 'Blanks'], ['currentRegion', 'Current region'], ['currentArray', 'Current array'], ['objects', 'Objects']
]
const RIGHT: [GoToKind, string][] = [
  ['rowDifferences', 'Row differences'], ['columnDifferences', 'Column differences'], ['precedents', 'Precedents'], ['dependents', 'Dependents'], ['lastCell', 'Last cell'],
  ['visible', 'Visible cells only'], ['conditionalFormats', 'Conditional formats'], ['validation', 'Data validation']
]
const TYPES: [keyof GoToTypes, string][] = [['numbers', 'Numbers'], ['text', 'Text'], ['logicals', 'Logicals'], ['errors', 'Errors']]

export function GoToSpecialDialog(): React.JSX.Element {
  const [kind, setKind] = useState<GoToKind>('notes')
  const [types, setTypes] = useState<Required<GoToTypes>>({ numbers: true, text: true, logicals: true, errors: true })
  const [allLevels, setAllLevels] = useState(false)
  const [same, setSame] = useState(false)
  const radio = ([id, label]: [GoToKind, string]) => (
    <div key={id}>
      <label className="check"><input type="radio" name="gts" checked={kind === id} onChange={() => setKind(id)} /> {label}</label>
      {id === 'formulas' && (
        <div className="gts-sub">
          {TYPES.map(([t, text]) => (
            <label key={t} className="check"><input type="checkbox" disabled={kind !== 'formulas' && kind !== 'constants'} checked={types[t]} onChange={(e) => setTypes({ ...types, [t]: e.target.checked })} /> {text}</label>
          ))}
        </div>
      )}
      {id === 'dependents' && (
        <div className="gts-sub">
          <label className="check"><input type="radio" name="gts-l" disabled={kind !== 'precedents' && kind !== 'dependents'} checked={!allLevels} onChange={() => setAllLevels(false)} /> Direct only</label>
          <label className="check"><input type="radio" name="gts-l" disabled={kind !== 'precedents' && kind !== 'dependents'} checked={allLevels} onChange={() => setAllLevels(true)} /> All levels</label>
        </div>
      )}
      {id === 'validation' && (
        <div className="gts-sub">
          <label className="check"><input type="radio" name="gts-s" disabled={kind !== 'conditionalFormats' && kind !== 'validation'} checked={!same} onChange={() => setSame(false)} /> All</label>
          <label className="check"><input type="radio" name="gts-s" disabled={kind !== 'conditionalFormats' && kind !== 'validation'} checked={same} onChange={() => setSame(true)} /> Same</label>
        </div>
      )}
    </div>
  )
  return (
    <Modal title="Go To Special" width={400} onOk={() => goToSpecial({ kind, types, allLevels, same })}>
      <fieldset className="box">
        <legend>Select</legend>
        <div className="gts-cols"><div>{LEFT.map(radio)}</div><div>{RIGHT.map(radio)}</div></div>
      </fieldset>
    </Modal>
  )
}

const OPERATIONS: [PasteOperation, string][] = [['none', 'None'], ['add', 'Add'], ['subtract', 'Subtract'], ['multiply', 'Multiply'], ['divide', 'Divide']]
/** What data from another program can be pasted as. */
const EXTERNAL = new Set<PasteWhat>(['all', 'values', 'formats'])

export function PasteSpecialDialog(): React.JSX.Element {
  const clip = useUi((s) => s.clip)
  const internal = !!clip && !clip.cut
  const [what, setWhat] = useState<PasteWhat>('all')
  const [operation, setOperation] = useState<PasteOperation>('none')
  const [skipBlanks, setSkip] = useState(false)
  const [transpose, setTranspose] = useState(false)
  if (clip?.cut) return <Modal title="Paste Special"><p>Cut cells can only be pasted as they are. Copy them to use Paste Special.</p></Modal>
  const canLink = internal && (what === 'all' || what === 'noBorders') && !skipBlanks && !transpose && operation === 'none'
  const run = (link: boolean) => {
    const opts = { mode: what, operation: pasteWritesContents(what) ? operation : 'none' as const, skipBlanks, transpose, link }
    try {
      if (internal) pasteInternal(opts)
      else void pasteClipboard(opts)
    } catch (e) {
      void useUi.getState().showMessage('Mythra Ledger', errorText(e))
    }
  }
  // Closed first: a message about the paste must stay open.
  const ok = (link: boolean) => { closeDialog(); run(link); return false }
  return (
    <Modal title="Paste Special" width={490} onOk={() => ok(false)} footer={<button className="btn" style={{ marginRight: 'auto' }} disabled={!canLink} onClick={() => ok(true)}>Paste Link</button>}>
      <fieldset className="box">
        <legend>Paste</legend>
        <div className="grid2 ps-grid">
          {PASTE_WHAT.map(({ id, label }) => (
            <label key={id} className="check"><input type="radio" name="pw" checked={what === id} disabled={!internal && !EXTERNAL.has(id)} onChange={() => setWhat(id)} /> {label}</label>
          ))}
        </div>
      </fieldset>
      <fieldset className="box">
        <legend>Operation</legend>
        <div className="grid2 ps-grid">
          {OPERATIONS.map(([id, label]) => (
            <label key={id} className="check"><input type="radio" name="po" checked={operation === id} disabled={!internal || !pasteWritesContents(what)} onChange={() => setOperation(id)} /> {label}</label>
          ))}
        </div>
      </fieldset>
      <div className="row gap">
        <label className="check"><input type="checkbox" checked={skipBlanks} onChange={(e) => setSkip(e.target.checked)} /> Skip blanks</label>
        <label className="check"><input type="checkbox" checked={transpose} onChange={(e) => setTranspose(e.target.checked)} /> Transpose</label>
      </div>
      {!internal && <div className="muted small">The clipboard holds data from another program: it can be pasted as it is, as text or as formatting only.</div>}
    </Modal>
  )
}
