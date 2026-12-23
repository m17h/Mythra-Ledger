/** Options > Formulas: iterative calculation (kept in the workbook) and error checking (kept per user). */
import { useEffect, useState } from 'react'
import { ERROR_CHECKS } from '@core/commands'
import { docOp, isPromise } from '../host/route'
import { useDoc } from '../state/doc'
import { useSettings } from '../state/settings'
import { useUi } from '../state/ui'
import { errorText } from './parts'
import './audit.css'

/** Excel's limits: 1 to 32,767 steps, any change from 0. */
export const clampIterations = (v: unknown): number => { const n = Math.round(Number(v)); return Number.isFinite(n) ? Math.min(32767, Math.max(1, n)) : 100 }
export const clampChange = (v: unknown): number => { const n = Number(v); return Number.isFinite(n) && n >= 0 ? n : 0.001 }

function NumberBox({ value, label, onCommit }: { value: number; label: string; onCommit: (text: string) => void }): React.JSX.Element {
  const [text, setText] = useState(String(value))
  useEffect(() => setText(String(value)), [value])
  return <input type="number" step="any" aria-label={label} value={text} onChange={(e) => setText(e.target.value)} onBlur={() => { onCommit(text); setText(String(value)) }} onKeyDown={(e) => { if (e.key === 'Enter') onCommit(text) }} />
}

export function FormulaOptions(): React.JSX.Element {
  const settings = useSettings()
  const wb = useDoc((s) => s.workbook)
  useDoc((s) => s.version)
  const it = { enabled: false, maxIterations: 100, maxChange: 0.001, ...wb.props.iterativeCalc }
  const ignored = wb.sheets.some((s) => s.props.ignoredErrors?.length)
  const setIt = (patch: Partial<typeof it>) => {
    const next = { ...it, ...patch }
    if (next.enabled !== it.enabled || next.maxIterations !== it.maxIterations || next.maxChange !== it.maxChange) wb.setWorkbookProps({ ...wb.props, iterativeCalc: next })
  }
  const reset = () => {
    const say = (e: unknown) => void useUi.getState().showMessage('Mythra Ledger', errorText(e))
    try { const r = docOp('resetIgnoredErrors'); if (isPromise(r)) r.catch(say) } catch (e) { say(e) }
  }
  return (
    <section className="bs-card bs-options">
      <h3>Formulas</h3>
      <label className="bs-option">
        <input type="checkbox" checked={it.enabled} onChange={(e) => setIt({ enabled: e.target.checked })} />
        <span><strong>Enable iterative calculation</strong><small>Formulas that refer to themselves are calculated again and again until the results settle. Saved with this workbook.</small></span>
      </label>
      <div className="bs-option bs-option-row">
        <span><strong>Maximum iterations</strong><small>Calculation stops after this many steps.</small></span>
        <span className="bs-inline"><NumberBox label="Maximum iterations" value={it.maxIterations} onCommit={(t) => setIt({ maxIterations: clampIterations(t) })} /></span>
      </div>
      <div className="bs-option bs-option-row">
        <span><strong>Maximum change</strong><small>Or once no result changes by more than this.</small></span>
        <span className="bs-inline"><NumberBox label="Maximum change" value={it.maxChange} onCommit={(t) => setIt({ maxChange: clampChange(t) })} /></span>
      </div>
      <label className="bs-option">
        <input type="checkbox" checked={settings.errorChecking} onChange={(e) => settings.update({ errorChecking: e.target.checked })} />
        <span><strong>Enable background error checking</strong><small>Marks cells that may hold a mistake with a green triangle in the corner. These rules decide what is marked, also in Formulas › Error Checking.</small></span>
      </label>
      <div className="bs-rules" role="group" aria-label="Error checking rules">
        {ERROR_CHECKS.map(([id, info]) => (
          <label key={id} className="bs-option">
            <input type="checkbox" checked={settings.errorRules[id]} onChange={(e) => settings.update({ errorRules: { ...settings.errorRules, [id]: e.target.checked } })} />
            <span>{info.rule}</span>
          </label>
        ))}
      </div>
      <div className="bs-option bs-option-row">
        <span><strong>Ignored errors</strong><small>Show the triangles again that were switched off with Ignore Error in this workbook.</small></span>
        <button type="button" className="btn" disabled={!ignored} onClick={reset}>Reset Ignored Errors</button>
      </div>
    </section>
  )
}
