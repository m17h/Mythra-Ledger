/** Format Control: what a form control does, and the cells it works with. */
import { useState } from 'react'
import { controlState, linkedCell, CONTROL_NAMES } from '@core/shapes/controls'
import { liveData, NO_LIVE, type LiveData } from '@core/shapes/live'
import type { ControlDef, ShapeDef } from '@core/shapes/types'
import { errorText, parsePlace, rangeText, useRangePicker } from '../audit/parts'
import { Field, Modal } from '../dialogs/Modal'
import { objectsCmd } from '../host/cmd'
import { hostFor } from '../host/current'
import { docQuery } from '../host/route'
import { useDocValue } from '../host/useDocValue'
import { useDoc } from '../state/doc'

export function ControlDialog({ sheetId, id }: { sheetId: string; id: string }): React.JSX.Element {
  const wb = useDoc((s) => s.workbook), sheet = wb.getSheet(sheetId), s = sheet?.props.shapes?.find((x) => x.id === id)
  const { value: live, pending } = useDocValue<LiveData>(() => (!sheet ? NO_LIVE : hostFor(wb) ? docQuery<LiveData>('objectData', { sheetId }) : liveData(wb, sheet)), [wb, sheetId, id], NO_LIVE)
  if (!s?.control || pending) return <Modal title="Format Control"><p role="status">{pending ? 'Loading…' : 'This control is no longer there.'}</p></Modal>
  return <Body sheetId={sheetId} s={s} live={live} />
}

function Body({ sheetId, s, live }: { sheetId: string; s: ShapeDef; live: LiveData }): React.JSX.Element {
  const c = s.control!, now = controlState(s, live), pick = useRangePicker()
  const list = c.type === 'listBox' || c.type === 'comboBox', ranged = c.type === 'scrollBar' || c.type === 'spinner', mark = c.type === 'checkBox' || c.type === 'optionButton'
  const [checked, setChecked] = useState(now.checked ?? false), [cell, setCell] = useState(linkedCell(s, live) ?? ''), [range, setRange] = useState(c.range ?? ''), [multi, setMulti] = useState<string>(c.multi ?? 'single')
  const [n, setN] = useState({ value: String(now.value ?? 0), min: String(c.min ?? 0), max: String(c.max ?? 100), step: String(c.step ?? 1), page: String(c.page ?? 10), lines: String(c.lines ?? 8) }), [error, setError] = useState('')
  const num = (label: string, k: keyof typeof n) => <Field label={label}><input type="number" min={0} max={30000} step={1} value={n[k]} onChange={(e) => setN({ ...n, [k]: e.target.value })} /></Field>
  const refOf = (text: string, one: boolean): string | undefined | null => {
    if (!text.trim()) return undefined
    const p = parsePlace(text)
    if (!p) return null
    return rangeText(one ? { start: p.range.start, end: p.range.start } : p.range, p.sheetId).replace(/^=/, '')
  }
  const no = (text: string) => { setError(text); return false }
  const ok = (): boolean | void => {
    const patch: Partial<ControlDef> = {}
    if (mark || list || ranged) {
      const to = refOf(cell, true)
      if (to === null) return no(`“${cell}” is not a cell. Type a reference such as $C$1.`)
      patch.cell = to
    }
    if (mark) patch.checked = checked
    if (list) {
      const from = refOf(range, false)
      if (from === null) return no(`“${range}” is not a range of cells. Type a reference such as $A$1:$A$9.`)
      patch.range = from
      if (c.type === 'comboBox') patch.lines = Math.max(1, Math.min(30000, Math.round(Number(n.lines)) || 8))
      else patch.multi = multi === 'single' ? undefined : (multi as ControlDef['multi'])
    }
    if (ranged) {
      const v = { value: Number(n.value), min: Number(n.min), max: Number(n.max), step: Number(n.step), page: Number(n.page) }
      if (Object.values(v).some((x) => !Number.isInteger(x) || x < 0 || x > 30000)) return no('Whole numbers from 0 to 30000 are possible here.')
      if (v.max < v.min) return no('The maximum must not be smaller than the minimum.')
      Object.assign(patch, { ...v, value: Math.max(v.min, Math.min(v.max, v.value)), step: Math.max(1, v.step) })
      if (c.type === 'spinner') delete patch.page
    }
    try { objectsCmd.setControl(useDoc.getState().workbook, sheetId, s.id, patch) } catch (e) { return no(errorText(e)) }
  }
  return (
    <Modal title={`Format ${CONTROL_NAMES[c.type]}`} width={400} modeless onOk={ok}>
      {mark && (
        <Field label="Value:">
          <select value={String(checked)} onChange={(e) => setChecked(e.target.value === 'mixed' ? 'mixed' : e.target.value === 'true')}>
            <option value="false">Unchecked</option><option value="true">Checked</option>{c.type === 'checkBox' && <option value="mixed">Mixed</option>}
          </select>
        </Field>
      )}
      {ranged && <>{num('Current value:', 'value')}{num('Minimum value:', 'min')}{num('Maximum value:', 'max')}{num('Incremental change:', 'step')}{c.type === 'scrollBar' && num('Page change:', 'page')}</>}
      {list && <Field label="Input range:"><input {...pick(range, setRange)} autoFocus aria-label="Input range" placeholder="$A$1:$A$9" /></Field>}
      {(mark || list || ranged) && <Field label="Cell link:"><input {...pick(cell, setCell)} aria-label="Cell link" placeholder="$C$1" /></Field>}
      {c.type === 'comboBox' && num('Drop down lines:', 'lines')}
      {c.type === 'listBox' && <Field label="Selection type:"><select value={multi} onChange={(e) => setMulti(e.target.value)}><option value="single">Single</option><option value="multi">Multi</option><option value="extended">Extend</option></select></Field>}
      <p className="muted">{list ? 'The cell gets the number of the chosen entry.' : c.type === 'optionButton' ? 'Option buttons of a group share this cell. It gets the number of the chosen button.' : c.type === 'checkBox' ? 'The cell gets TRUE or FALSE.' : 'The cell gets the value. Select cells on the sheet to fill in the box used last.'}</p>
      {error && <p role="alert" className="dlg-error">{error}</p>}
    </Modal>
  )
}
