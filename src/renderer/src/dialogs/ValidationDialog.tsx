/**
 * Data Validation dialog (Settings / Input Message / Error Alert).
 */
import { useState } from 'react'
import { rangesIntersect, type RangeAddress } from '@core/model/address'
import { newId } from '@core/model/workbook'
import { cmd } from '../host/cmd'
import type { DataValidation } from '@core/model/types'
import { Field, Modal } from './Modal'
import { ctx } from '../commands/actions'
import { validationAt } from '../grid/validation'
import { shownList, shownValue, storedList, storedValue } from '@core/commands/boxText'
import { foreignSigns } from '@core/locale/formulaText'
import { region } from '@core/locale/region'
import { useUi } from '../state/ui'

const TYPES: [DataValidation['type'], string][] = [
  ['any', 'Any value'],
  ['whole', 'Whole number'],
  ['decimal', 'Decimal'],
  ['list', 'List'],
  ['date', 'Date'],
  ['time', 'Time'],
  ['textLength', 'Text length'],
  ['custom', 'Custom']
]
const OPS: [NonNullable<DataValidation['operator']>, string][] = [
  ['between', 'between'],
  ['notBetween', 'not between'],
  ['equal', 'equal to'],
  ['notEqual', 'not equal to'],
  ['greaterThan', 'greater than'],
  ['lessThan', 'less than'],
  ['greaterThanOrEqual', 'greater than or equal to'],
  ['lessThanOrEqual', 'less than or equal to']
]

/** Remove `ranges` from existing validations (splitting is approximated by dropping overlapping parts). */
function subtract(list: DataValidation[], ranges: RangeAddress[]): DataValidation[] {
  return list
    .map((dv) => ({ ...dv, ranges: dv.ranges.filter((r) => !ranges.some((s) => rangesIntersect(r, s) && r.start.row >= s.start.row && r.end.row <= s.end.row && r.start.col >= s.start.col && r.end.col <= s.end.col)) }))
    .filter((dv) => dv.ranges.length)
}

/** A kept rule as it was typed: dates as dates, lists and formulas with the separators of the region. */
const shown = (dv: DataValidation | undefined, i: number): string => {
  const f = dv?.formulas[i] ?? ''
  return dv?.type === 'list' ? shownList(f) : shownValue(f, dv?.type === 'date' || dv?.type === 'time' ? dv.type : undefined)
}

export function ValidationDialog(): React.JSX.Element {
  const { sheet, wb, sheetId, sel } = ctx()
  const existing = validationAt(sheet, sel.active.row, sel.active.col)
  const [tab, setTab] = useState<'settings' | 'input' | 'error'>('settings')
  const [type, setType] = useState<DataValidation['type']>(existing?.type ?? 'any')
  const [op, setOp] = useState<NonNullable<DataValidation['operator']>>(existing?.operator ?? 'between')
  const [f1, setF1] = useState(() => shown(existing, 0))
  const [f2, setF2] = useState(() => shown(existing, 1))
  const [allowBlank, setAllowBlank] = useState(existing?.allowBlank ?? true)
  const [dropdown, setDropdown] = useState(existing?.showDropdown ?? true)
  const [promptTitle, setPromptTitle] = useState(existing?.promptTitle ?? '')
  const [prompt, setPrompt] = useState(existing?.prompt ?? '')
  const [showErr, setShowErr] = useState(existing?.showErrorAlert ?? true)
  const [errStyle, setErrStyle] = useState<NonNullable<DataValidation['errorStyle']>>(existing?.errorStyle ?? 'stop')
  const [errTitle, setErrTitle] = useState(existing?.errorTitle ?? '')
  const [errMsg, setErrMsg] = useState(existing?.errorMessage ?? '')
  const needsOp = type !== 'any' && type !== 'list' && type !== 'custom'
  const two = needsOp && (op === 'between' || op === 'notBetween')

  const apply = (): boolean | void => {
    const typed = type === 'any' ? [] : two ? [f1, f2] : [f1]
    const list = type === 'list' ? storedList(f1) : undefined
    const problem = typed.map((t) => foreignSigns(t.trim())).find(Boolean) ?? (list && 'problem' in list ? list.problem : undefined)
    if (problem) { void useUi.getState().showMessage('Data Validation', problem); return false }
    const formulas = list && 'list' in list ? [list.list] : typed.map((t) => storedValue(t))
    const rest = subtract(sheet.props.dataValidations, sel.ranges)
    const next: DataValidation[] = type === 'any' && !prompt && !promptTitle
      ? rest
      : [
          ...rest,
          {
            id: newId('dv'),
            ranges: sel.ranges,
            type,
            operator: needsOp ? op : undefined,
            formulas,
            allowBlank,
            showDropdown: type === 'list' ? dropdown : undefined,
            promptTitle: promptTitle || undefined,
            prompt: prompt || undefined,
            showErrorAlert: showErr ? undefined : false,
            errorStyle: errStyle,
            errorTitle: errTitle || undefined,
            errorMessage: errMsg || undefined
          }
        ]
    cmd.setSheetProps(wb, sheetId, { dataValidations: next }, { label: 'Data validation' })
  }

  return (
    <Modal
      title="Data Validation"
      width={460}
      onOk={apply}
      footer={<button className="btn" onClick={() => { setType('any'); setF1(''); setF2(''); setPrompt(''); setPromptTitle(''); setErrMsg(''); setErrTitle(''); setShowErr(true) }}>Clear All</button>}
    >
      <div className="tabs-row">
        <button className={`tab ${tab === 'settings' ? 'active' : ''}`} onClick={() => setTab('settings')}>Settings</button>
        <button className={`tab ${tab === 'input' ? 'active' : ''}`} onClick={() => setTab('input')}>Input Message</button>
        <button className={`tab ${tab === 'error' ? 'active' : ''}`} onClick={() => setTab('error')}>Error Alert</button>
      </div>
      {tab === 'settings' && (
        <>
          <Field label="Allow:">
            <select value={type} onChange={(e) => setType(e.target.value as DataValidation['type'])}>
              {TYPES.map(([id, label]) => <option key={id} value={id}>{label}</option>)}
            </select>
          </Field>
          {type !== 'any' && (
            <label className="check"><input type="checkbox" checked={allowBlank} onChange={(e) => setAllowBlank(e.target.checked)} /> Ignore blank</label>
          )}
          {type === 'list' && (
            <label className="check"><input type="checkbox" checked={dropdown} onChange={(e) => setDropdown(e.target.checked)} /> In-cell dropdown</label>
          )}
          {needsOp && (
            <Field label="Data:">
              <select value={op} onChange={(e) => setOp(e.target.value as typeof op)}>
                {OPS.map(([id, label]) => <option key={id} value={id}>{label}</option>)}
              </select>
            </Field>
          )}
          {type === 'list' && (
            <Field label="Source:">
              <input value={f1} onChange={(e) => setF1(e.target.value)} placeholder={`${['Yes', 'No', 'Maybe'].join(region().list)}   or   =$A$1:$A$10`} />
            </Field>
          )}
          {type === 'custom' && (
            <Field label="Formula:">
              <input className="mono" value={f1} onChange={(e) => setF1(e.target.value)} placeholder="=A1>0" />
            </Field>
          )}
          {needsOp && (
            <Field label={two ? 'Minimum:' : 'Value:'}>
              <input value={f1} onChange={(e) => setF1(e.target.value)} />
            </Field>
          )}
          {two && (
            <Field label="Maximum:">
              <input value={f2} onChange={(e) => setF2(e.target.value)} />
            </Field>
          )}
        </>
      )}
      {tab === 'input' && (
        <>
          <Field label="Title:"><input value={promptTitle} onChange={(e) => setPromptTitle(e.target.value)} /></Field>
          <Field label="Input message:"><textarea className="dlg-textarea" rows={4} value={prompt} onChange={(e) => setPrompt(e.target.value)} /></Field>
        </>
      )}
      {tab === 'error' && (
        <>
          <label className="check"><input type="checkbox" checked={showErr} onChange={(e) => setShowErr(e.target.checked)} /> Show error alert after invalid data is entered</label>
          <Field label="Style:">
            <select value={errStyle} onChange={(e) => setErrStyle(e.target.value as typeof errStyle)}>
              <option value="stop">Stop</option>
              <option value="warning">Warning</option>
              <option value="information">Information</option>
            </select>
          </Field>
          <Field label="Title:"><input value={errTitle} onChange={(e) => setErrTitle(e.target.value)} /></Field>
          <Field label="Error message:"><textarea className="dlg-textarea" rows={4} value={errMsg} onChange={(e) => setErrMsg(e.target.value)} /></Field>
        </>
      )}
    </Modal>
  )
}
