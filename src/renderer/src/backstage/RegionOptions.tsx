/** File > Options > Regional format: how numbers, dates and formulas are typed and shown. */
import { useState } from 'react'
import { formatValue } from '@core/format'
import { dateToSerial } from '@core/model/dates'
import { localFormula } from '@core/locale/formulaText'
import { currencyCode, region } from '@core/locale/region'
import { REGIONS, regionFor, regionName, systemRegionName, validSeparator, type RegionSetting } from '../state/region'
import { useSettings } from '../state/settings'

function Sign({ label, value, taken, auto, onCommit }: { label: string; value: string | undefined; taken: string; auto: string; onCommit: (c: string | undefined) => void }): React.JSX.Element {
  const [text, setText] = useState(value ?? auto), [bad, setBad] = useState('')
  const commit = () => {
    const c = text === '' ? auto : text
    if (!validSeparator(c)) return setBad('Type one sign, such as a comma, a dot or a space.')
    if (c === taken) return setBad('The two separators must be different.')
    setBad('')
    setText(c)
    onCommit(c)
  }
  return (
    <label className="bs-option bs-option-row">
      <span><strong>{label}</strong>{bad && <small className="error-text" role="alert">{bad}</small>}</span>
      <input type="text" className="bs-sign" spellCheck={false} aria-label={label} maxLength={1} value={text} aria-invalid={!!bad} onChange={(e) => { setText(e.target.value); setBad('') }} onBlur={commit} onKeyDown={(e) => { if (e.key === 'Enter') commit() }} />
    </label>
  )
}

export function RegionOptions(): React.JSX.Element {
  const setting = useSettings((s) => s.region), update = useSettings((s) => s.update)
  const base = regionFor({ tag: setting.tag }), own = setting.decimal !== undefined || setting.thousands !== undefined
  const set = (next: RegionSetting) => update({ region: next })
  const now = region(), date = dateToSerial(new Date().getFullYear(), 12, 24)
  return (
    <section className="bs-card bs-options">
      <h3>Regional format</h3>
      <label className="bs-option bs-option-row">
        <span><strong>Region</strong><small>How numbers, dates, currency and formulas are typed and shown. Your files are the same in every region.</small></span>
        <select aria-label="Region" value={setting.tag} onChange={(e) => set({ tag: e.target.value })}>
          <option value="">Use system setting ({systemRegionName()})</option>
          {REGIONS.map((t): [string, string] => [t, regionName(t)]).sort((a, b) => a[1].localeCompare(b[1])).map(([t, n]) => <option key={t} value={t}>{n}</option>)}
          {setting.tag && !REGIONS.includes(setting.tag) && <option value={setting.tag}>{regionName(setting.tag)}</option>}
        </select>
      </label>
      <label className="bs-option">
        <input type="checkbox" checked={!own} onChange={(e) => set(e.target.checked ? { tag: setting.tag } : { tag: setting.tag, decimal: base.decimal, thousands: base.thousands })} />
        <span><strong>Use the separators of the region</strong><small>Turn this off to choose the decimal and thousands separators yourself.</small></span>
      </label>
      {own && <Sign key={`d${setting.tag}${setting.decimal}`} label="Decimal separator" value={setting.decimal} auto={base.decimal} taken={setting.thousands ?? base.thousands} onCommit={(decimal) => set({ ...setting, decimal })} />}
      {own && <Sign key={`t${setting.tag}${setting.thousands}`} label="Thousands separator" value={setting.thousands} auto={base.thousands} taken={setting.decimal ?? base.decimal} onCommit={(thousands) => set({ ...setting, thousands })} />}
      <div className="bs-region-sample" aria-label="Examples">
        <span>{formatValue(1234.5, '#,##0.00')}</span><span>{formatValue(1234.5, currencyCode())}</span><span>{formatValue(date, 'm/d/yyyy')}</span><span>{formatValue(date, '[$-F800]dddd, mmmm d, yyyy')}</span><span className="mono">{localFormula('=ROUND(A1,2)', now)}</span>
      </div>
    </section>
  )
}
