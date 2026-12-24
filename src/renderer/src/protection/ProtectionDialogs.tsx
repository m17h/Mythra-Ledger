/** Review > Protect Sheet, Allow Edit Ranges, Protect Workbook; File > Info > Protect Workbook; every password prompt. */
import { useState } from 'react'
import { MAX_PASSWORD, newPasswordCheck } from '@core/crypto/passwords'
import { DEFAULT_PERMISSIONS, type EditRangeInput } from '@core/commands'
import { PERMISSIONS, protectionOf, type Permission } from '@core/model/protection'
import { formatRange, type RangeAddress } from '@core/model/address'
import { referenceParts } from '@core/locale/formulaText'
import { region } from '@core/locale/region'
import { errorText, parsePlace, rangeText, useRangePicker } from '../audit/parts'
import { closeDialog, Field, Modal } from '../dialogs/Modal'
import { useDoc } from '../state/doc'
import { useUi, type DialogState } from '../state/ui'
import { protectSheet, protectWorkbook, setEditRanges, setSaveOptions } from './actions'
import './protection.css'

const LOST = 'A lost or forgotten password cannot be recovered. Passwords are case-sensitive.'

function PasswordField({ label, value, onChange, autoFocus, disabled }: { label: string; value: string; onChange: (v: string) => void; autoFocus?: boolean; disabled?: boolean }): React.JSX.Element {
  return <Field label={label}><input type="password" autoComplete="off" spellCheck={false} maxLength={MAX_PASSWORD} autoFocus={autoFocus} disabled={disabled} value={value} onChange={(e) => onChange(e.target.value)} /></Field>
}
const Problem = ({ text }: { text: string }) => (text ? <p className="pw-problem" role="alert">{text}</p> : null)

/** Runs one thing at a time, closing the dialog when it is done and showing what went wrong otherwise. */
function useSubmit(): { busy: boolean; error: string; setError: (t: string) => void; go: (fn: () => Promise<unknown>, done?: () => void) => false } {
  const [busy, setBusy] = useState(false), [error, setError] = useState('')
  return {
    busy, error, setError,
    go: (fn, done = closeDialog) => {
      if (busy) return false
      setBusy(true)
      setError('')
      fn().then(() => { setBusy(false); done() }, (e: unknown) => { setBusy(false); setError(errorText(e)) })
      return false
    }
  }
}

/** Second step of every new password. */
function Confirm({ title, password, back, submit }: { title: string; password: string; back: () => void; submit: () => Promise<unknown> }): React.JSX.Element {
  const [again, setAgain] = useState(''), task = useSubmit()
  const ok = () => {
    if (again !== password) { task.setError('The two passwords are not the same. Type the password again.'); setAgain(''); return false }
    return task.go(submit)
  }
  return (
    <Modal title={title} width={360} onOk={ok} onCancel={() => { back(); return false }}>
      <PasswordField label="Reenter password to proceed:" autoFocus value={again} onChange={setAgain} />
      <Problem text={task.error} />
      <p className="muted small">{LOST}</p>
    </Modal>
  )
}

/** Asks for an existing password, until it is right or the user gives up. */
export function PasswordDialog({ d }: { d: Extract<DialogState, { type: 'password' }> }): React.JSX.Element {
  const [pw, setPw] = useState(''), task = useSubmit()
  const ok = () => task.go(async () => {
    try { await d.submit(pw) } catch (e) { setPw(''); throw e }
  }, () => { if (useUi.getState().dialog === d) closeDialog() })
  return (
    <Modal title={d.title} width={380} onOk={ok} okLabel={d.okLabel} cancelLabel={d.other} onCancel={d.onCancel}>
      {d.message && <p>{d.message}</p>}
      <PasswordField label="Password:" autoFocus value={pw} onChange={setPw} />
      <Problem text={task.error} />
      {task.busy && <p className="muted small" role="status">Checking the password…</p>}
    </Modal>
  )
}

export function ProtectSheetDialog(): React.JSX.Element {
  const [sheetId] = useState(() => useDoc.getState().activeSheetId)
  const [pw, setPw] = useState(''), [step, setStep] = useState(0), [allow, setAllow] = useState<ReadonlySet<Permission>>(new Set(DEFAULT_PERMISSIONS)), task = useSubmit()
  const toggle = (p: Permission) => {
    const next = new Set(allow)
    if (!next.delete(p)) next.add(p)
    // Locked cells cannot be selected without the unlocked ones.
    if (p === 'allowSelectLockedCells' && next.has(p)) next.add('allowSelectUnlockedCells')
    if (p === 'allowSelectUnlockedCells' && !next.has(p)) next.delete('allowSelectLockedCells')
    setAllow(next)
  }
  const submit = () => protectSheet(sheetId, [...allow], pw)
  if (step) return <Confirm title="Confirm Password" password={pw} back={() => setStep(0)} submit={submit} />
  return (
    <Modal title="Protect Sheet" width={400} onOk={() => { if (pw) { setStep(1); return false } return task.go(submit) }}>
      <PasswordField label="Password to unprotect sheet (optional):" autoFocus value={pw} onChange={setPw} />
      <fieldset className="pw-list">
        <legend>Allow all users of this worksheet to:</legend>
        <div className="list-box">
          {PERMISSIONS.map(([p, label]) => <label key={p} className="check block"><input type="checkbox" checked={allow.has(p)} onChange={() => toggle(p)} /> {label}</label>)}
        </div>
      </fieldset>
      <Problem text={task.error} />
      <p className="muted small">Protects cells that are locked (Format Cells, Protection) from accidental changes. This is not encryption: the contents can still be read. A lost password cannot be recovered.</p>
    </Modal>
  )
}

export function ProtectWorkbookDialog(): React.JSX.Element {
  const [pw, setPw] = useState(''), [step, setStep] = useState(0), task = useSubmit()
  const submit = () => protectWorkbook(pw)
  if (step) return <Confirm title="Confirm Password" password={pw} back={() => setStep(0)} submit={submit} />
  return (
    <Modal title="Protect Structure" width={400} onOk={() => { if (pw) { setStep(1); return false } return task.go(submit) }}>
      <p>Sheets can no longer be added, deleted, renamed, moved, hidden or shown.</p>
      <PasswordField label="Password (optional):" autoFocus value={pw} onChange={setPw} />
      <Problem text={task.error} />
      <p className="muted small">Prevents accidental changes. This is not encryption: use Encrypt with Password on the File tab to keep others from opening the workbook. A lost password cannot be recovered.</p>
    </Modal>
  )
}

/** File > Info > Protect Workbook: password to modify, read-only recommended. */
export function SaveOptionsDialog(): React.JSX.Element {
  const [old] = useState(() => useDoc.getState().workbook.props.fileSharing)
  const [recommend, setRecommend] = useState(!!old?.readOnlyRecommended), [pw, setPw] = useState(old?.password ? null as string | null : ''), [step, setStep] = useState(0), task = useSubmit()
  const submit = () => setSaveOptions(recommend, pw ?? undefined)
  if (step) return <Confirm title="Confirm Password to Modify" password={pw!} back={() => setStep(0)} submit={submit} />
  return (
    <Modal title="Password to Modify" width={400} onOk={() => { if (pw) { setStep(1); return false } return task.go(submit) }}>
      {pw === null
        ? <div className="row gap pw-kept"><span>This workbook has a password to modify.</span><button type="button" className="btn" onClick={() => setPw('')}>Change or Remove</button></div>
        : <PasswordField label={old?.password ? 'New password to modify (empty removes it):' : 'Password to modify (optional):'} autoFocus value={pw} onChange={setPw} />}
      <label className="check block"><input type="checkbox" checked={recommend} onChange={(e) => setRecommend(e.target.checked)} /> Read-only recommended</label>
      <Problem text={task.error} />
      <p className="muted small">Asked for the next time the workbook is opened. Without the password it can still be read, and saved under another name. This is not encryption. A lost password cannot be recovered.</p>
    </Modal>
  )
}

/** File > Info > Protect Workbook > Encrypt with Password. */
export function EncryptDialog({ d }: { d: Extract<DialogState, { type: 'encrypt' }> }): React.JSX.Element {
  const [pw, setPw] = useState(''), [step, setStep] = useState(0), task = useSubmit()
  if (step) return <Confirm title="Confirm Password" password={pw} back={() => setStep(0)} submit={() => d.submit(pw)} />
  return (
    <Modal title="Encrypt Document" width={400} onOk={() => {
      if (pw) { setStep(1); return false }
      if (!d.encrypted) { task.setError('Type a password.'); return false }
      return task.go(() => d.submit(''))
    }}>
      <p>Encrypt the contents of this file with a password.</p>
      <PasswordField label={d.encrypted ? 'New password (empty removes the encryption):' : 'Password:'} autoFocus value={pw} onChange={setPw} />
      <Problem text={task.error} />
      <p className="muted small">If you lose the password, the workbook cannot be opened again: it cannot be recovered. Passwords are case-sensitive. Takes effect when you save.</p>
    </Modal>
  )
}

// ----- Allow Edit Ranges ----------------------------------------------------------------------------

const refs = (list: readonly RangeAddress[]) => list.map((r) => formatRange(r)).join(`${region().list} `)

export function EditRangesDialog(): React.JSX.Element {
  const [sheetId] = useState(() => useDoc.getState().activeSheetId)
  const wb = useDoc((s) => s.workbook)
  useDoc((s) => s.version)
  const sheet = wb.getSheet(sheetId), guarded = !!protectionOf(sheet), list = (sheet?.props.protectedRanges ?? []) as EditRangeInput[]
  const [at, setAt] = useState(0), [edit, setEdit] = useState<{ index: number | null } | null>(null), task = useSubmit()
  const i = Math.min(at, list.length - 1), cur = list[i] as EditRangeInput | undefined
  if (edit) return <EditRange sheetId={sheetId} list={list} index={edit.index} done={() => setEdit(null)} />
  const remove = () => task.go(() => setEditRanges(sheetId, list.filter((_, k) => k !== i)), () => {})
  return (
    <Modal title="Allow Edit Ranges" width={520} modeless footer={<button type="button" className="btn" disabled={guarded} onClick={() => useUi.getState().openDialog({ type: 'protectSheet' })}>Protect Sheet…</button>}>
      <p>Cells that can still be changed when the sheet is protected, if you like after a password:</p>
      <div className="er-body">
        <div className="list-box er-list">
          <table className="dlg-table" aria-label="Edit ranges">
            <thead><tr><th>Title</th><th>Refers to cells</th><th>Password</th></tr></thead>
            <tbody>{list.map((r, k) => (
              <tr key={r.id} className={k === i ? 'selected' : ''} aria-selected={k === i} onClick={() => setAt(k)} onDoubleClick={() => !guarded && setEdit({ index: k })}>
                <td>{r.name}</td><td className="mono">{refs(r.ranges)}</td><td>{r.password ? 'Yes' : 'No'}</td>
              </tr>
            ))}</tbody>
          </table>
          {!list.length && <p className="muted small er-none">No ranges yet. Without one, only cells with “Locked” switched off can be changed.</p>}
        </div>
        <div className="er-buttons">
          <button type="button" className="btn" disabled={guarded} onClick={() => setEdit({ index: null })}>New…</button>
          <button type="button" className="btn" disabled={guarded || !cur} onClick={() => setEdit({ index: i })}>Modify…</button>
          <button type="button" className="btn" disabled={guarded || !cur || task.busy} onClick={remove}>Delete</button>
        </div>
      </div>
      {guarded && <p className="muted small">The sheet is protected. Unprotect it to change the ranges.</p>}
      <Problem text={task.error} />
    </Modal>
  )
}

function EditRange({ sheetId, list, index, done }: { sheetId: string; list: EditRangeInput[]; index: number | null; done: () => void }): React.JSX.Element {
  const old = index === null ? undefined : list[index], pick = useRangePicker(), task = useSubmit()
  const [name, setName] = useState(old?.name ?? `Range${list.length + 1}`), [step, setStep] = useState(0)
  const [cells, setCells] = useState(old ? refs(old.ranges) : () => useDoc.getState().selection.ranges.map((r) => rangeText(r, sheetId)).join(region().list))
  const [pw, setPw] = useState(old?.password ? null as string | null : '')
  const submit = async () => {
    const ranges = referenceParts(cells).map((t) => {
      const p = parsePlace(t)
      if (!p || p.sheetId !== sheetId) throw new Error(`“${t.trim()}” is not a range of cells on this sheet.`)
      return p.range
    })
    const { password: _old, ...rest } = old ?? { name, ranges }
    const password = pw === null ? old?.password : pw ? await newPasswordCheck(pw) : undefined
    const next: EditRangeInput = { ...rest, name, ranges, ...(password ? { password } : {}) }
    await setEditRanges(sheetId, index === null ? [...list, next] : list.map((r, k) => (k === index ? next : r)))
  }
  if (step) return <Confirm title="Confirm Password" password={pw!} back={() => setStep(0)} submit={async () => { try { await submit() } catch (e) { setStep(0); task.setError(errorText(e)); throw e } done(); return new Promise(() => {}) }} />
  return (
    <Modal title={old ? 'Modify Range' : 'New Range'} width={400} modeless onOk={() => { if (pw) { setStep(1); return false } return task.go(submit, done) }} onCancel={() => { done(); return false }}>
      <Field label="Title:"><input autoFocus value={name} maxLength={255} onChange={(e) => setName(e.target.value)} /></Field>
      <Field label="Refers to cells:"><input {...pick(cells, setCells)} /></Field>
      {pw === null
        ? <div className="row gap pw-kept"><span>This range has a password.</span><button type="button" className="btn" onClick={() => setPw('')}>Change or Remove</button></div>
        : <PasswordField label="Range password (optional):" value={pw} onChange={setPw} />}
      <Problem text={task.error} />
    </Modal>
  )
}
