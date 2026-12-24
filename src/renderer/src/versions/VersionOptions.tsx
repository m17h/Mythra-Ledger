/** The part of File > Options about version history, and the small dialog that names a version. */
import { useEffect, useState } from 'react'
import { countText } from '@core/format'
import { MAX_VERSION_NAME, type VersionLimits, type VersionUsage } from '../../../shared/versions'
import { Field, Modal } from '../dialogs/Modal'
import { errorText } from '../state/helpers'
import { useUi, type DialogState } from '../state/ui'
import { versionsApi } from './versions'

const SPACE: [number, string][] = [[250, '250 MB'], [1024, '1 GB'], [5120, '5 GB'], [20480, '20 GB'], [102400, '100 GB']]
const AGE: [number, string][] = [[30, '30 days'], [90, '90 days'], [365, '1 year'], [0, 'No limit']]
const COUNT = [10, 25, 50, 100, 250]
const mb = (bytes: number): string => (bytes >= 1024 ** 3 ? `${(bytes / 1024 ** 3).toFixed(1)} GB` : `${Math.max(bytes ? 1 : 0, Math.round(bytes / 1024 ** 2))} MB`)
/** A value from elsewhere is shown as it is. */
const withValue = (list: [number, string][], v: number, text: string): [number, string][] => (list.some(([n]) => n === v) ? list : [...list, [v, text]])

export function VersionOptions(): React.JSX.Element | null {
  const api = versionsApi(), [limits, setLimits] = useState<VersionLimits | null>(null), [usage, setUsage] = useState<VersionUsage | null>(null), [error, setError] = useState('')
  const refresh = () => { void api?.usage().then(setUsage, () => {}) }
  useEffect(() => { void api?.limits().then(setLimits, () => {}); refresh() }, []) // eslint-disable-line react-hooks/exhaustive-deps
  if (!api) return null
  const set = async (patch: Partial<VersionLimits>) => {
    if (!limits) return
    const next = { ...limits, ...patch }, fewer = next.perWorkbook < limits.perWorkbook || next.totalMB < limits.totalMB || (next.days !== 0 && (limits.days === 0 || next.days < limits.days))
    if (fewer && usage?.versions && await useUi.getState().showMessage('Keep fewer versions?', 'Versions beyond the new limits are deleted now. Versions you named or keep forever stay.', ['Change', 'Cancel']) !== 'Change') return
    setError('')
    await api.setLimits(next).then(setLimits, (e) => setError(errorText(e)))
    refresh()
  }
  const all = async () => {
    if (await useUi.getState().showMessage('Delete all versions?', 'Every stored version of every workbook is deleted, also those you named or keep forever. The workbooks themselves are not touched. This cannot be undone.', ['Delete All', 'Cancel']) !== 'Delete All') return
    setError('')
    await api.removeAll().catch((e) => setError(errorText(e)))
    refresh()
  }
  const off = !limits?.on
  return (
    <section className="bs-card bs-options">
      <h3>Version History</h3>
      <label className="bs-option">
        <input type="checkbox" checked={!!limits?.on} disabled={!limits} onChange={(e) => void set({ on: e.target.checked })} />
        <span><strong>Keep versions of saved workbooks</strong><small>Each time you save, Mythra Ledger keeps a copy in its own data folder on this computer. Encrypted workbooks stay encrypted there. File › Version History shows and restores them.</small></span>
      </label>
      <label className="bs-option bs-option-row"><span><strong>Versions of one workbook</strong><small>Older ones get sparser with time.</small></span>
        <select aria-label="Versions of one workbook" disabled={off} value={limits?.perWorkbook ?? 50} onChange={(e) => void set({ perWorkbook: Number(e.target.value) })}>{withValue(COUNT.map((n) => [n, String(n)]), limits?.perWorkbook ?? 50, String(limits?.perWorkbook)).map(([n, t]) => <option key={n} value={n}>{t}</option>)}</select></label>
      <label className="bs-option bs-option-row"><span><strong>Keep them for</strong><small>Versions you name or keep forever stay.</small></span>
        <select aria-label="Keep versions for" disabled={off} value={limits?.days ?? 90} onChange={(e) => void set({ days: Number(e.target.value) })}>{withValue(AGE, limits?.days ?? 90, `${limits?.days} days`).map(([n, t]) => <option key={n} value={n}>{t}</option>)}</select></label>
      <label className="bs-option bs-option-row"><span><strong>Space for all versions</strong><small>No version is kept of a workbook larger than a fifth of this.</small></span>
        <select aria-label="Space for all versions" disabled={off} value={limits?.totalMB ?? 1024} onChange={(e) => void set({ totalMB: Number(e.target.value) })}>{withValue(SPACE, limits?.totalMB ?? 1024, mb((limits?.totalMB ?? 0) * 1024 ** 2)).map(([n, t]) => <option key={n} value={n}>{t}</option>)}</select></label>
      <div className="bs-option bs-option-row"><span><strong>Stored now</strong><small>{usage ? (usage.versions ? `${countText(usage.versions)} ${usage.versions === 1 ? 'version' : 'versions'} of ${countText(usage.workbooks)} ${usage.workbooks === 1 ? 'workbook' : 'workbooks'}, ${mb(usage.bytes)}` : 'No versions') : '…'}</small></span>
        <button type="button" className="bs-update-check" disabled={!usage?.versions} onClick={() => void all()}>Delete All…</button></div>
      {error && <p className="bad small" role="alert">{error}</p>}
    </section>
  )
}

export function VersionNameDialog({ d }: { d: Extract<DialogState, { type: 'versionName' }> }): React.JSX.Element {
  const [name, setName] = useState(d.value)
  return (
    <Modal title="Name Version" width={360} onOk={() => { d.done(name.trim()) }} onCancel={() => { d.done(null) }}>
      <Field label="Name:"><input autoFocus value={name} maxLength={MAX_VERSION_NAME} placeholder="Before the audit" onChange={(e) => setName(e.target.value)} /></Field>
      <p className="muted small">A version with a name is kept until you delete it.</p>
    </Modal>
  )
}
