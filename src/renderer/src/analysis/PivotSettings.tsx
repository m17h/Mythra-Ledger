/** PivotTable dialogs: options, field settings, grouping, calculated fields and items, filters, move, filter pages. */
import { boxNumber, typedNumber } from '@core/commands/boxText'
import { foreignSigns, invariantFormula, localFormula } from '@core/locale/formulaText'
import { useMemo, useState } from 'react'
import { formatRange, parseSheetRange } from '@core/model/address'
import type { PivotFieldInfo } from '@core/commands'
import { formatValue } from '@core/format'
import { parseInput } from '@core/commands/input'
import { DATE_PERIODS } from '@core/pivot/filters'
import { DATE_UNITS, DATE_UNIT_LABELS } from '@core/pivot/groups'
import { quotePivotName } from '@core/pivot/formula'
import { AGG_LABELS, valueFieldName } from '@core/pivot/items'
import type { PivotAggregation, PivotAxisField, PivotCalcItem, PivotDateUnit, PivotDef, PivotFilterOp, PivotLabelFilter, PivotOptions, PivotValueFilter } from '@core/pivot/types'
import { cmd } from '../host/cmd'
import { docCall } from '../host/route'
import { useDocValue } from '../host/useDocValue'
import { useDoc } from '../state/doc'
import { useUi, type DialogState } from '../state/ui'
import { selectRange } from '../commands/nav'
import { Field, Modal, closeDialog } from '../dialogs/Modal'
import { editPivot, fieldsOf, modernize, pivotOf, rememberPivot, tryPivot, type PivotHit } from './pivotCalls'
import './analysis.css'

type What = Extract<DialogState, { type: 'pivot' }>
const same = (a: string, b: string) => a.toLowerCase() === b.toLowerCase()

export function PivotDialog({ d }: { d: What }): React.JSX.Element {
  // The definition as it was when the dialog opened.
  const [hit] = useState(() => pivotOf(d.sheetId, d.pivotId))
  if (!hit) return <Modal title="PivotTable"><p>The PivotTable no longer exists.</p></Modal>
  if (hit.pivot.readOnly) return <Modal title={hit.pivot.name} width={440}><p>{hit.pivot.readOnly}</p><p className="muted">It is kept exactly as it is and written back to the file unchanged. To change it, open the workbook in Excel.</p></Modal>
  const f = d.field ?? ''
  switch (d.what) {
    case 'options': return <OptionsDialog hit={hit} />
    case 'field': return <FieldDialog hit={hit} field={f} />
    case 'group': return <GroupingDialog hit={hit} field={f} />
    case 'calcField': return <CalcFieldDialog hit={hit} />
    case 'calcItem': return <CalcItemDialog hit={hit} field={f} />
    case 'labelFilter': return <LabelFilterDialog hit={hit} field={f} />
    case 'valueFilter': return <ValueFilterDialog hit={hit} field={f} />
    case 'top10': return <TopDialog hit={hit} field={f} />
    case 'move': return <MoveDialog hit={hit} />
    case 'pages': return <PagesDialog hit={hit} />
  }
}

/** Fields of the pivot (empty while the host answers or when the source is gone). */
function useFields(p: PivotDef, items: string[] = []): PivotFieldInfo[] {
  return useDocValue(() => {
    try {
      const r = fieldsOf(p, items)
      return r instanceof Promise ? r.catch(() => []) : r
    } catch {
      return []
    }
  }, [p, items.join('\u0001')], [] as PivotFieldInfo[]).value
}

/** Run a change behind the dialog: it stays open with the message when the change is refused. */
function useApply(hit: PivotHit): { error: string; setError: (text: string) => void; apply: (edits: Parameters<typeof cmd.editPivot>[3], label: string, done?: () => void) => false } {
  const [error, setError] = useState('')
  return {
    error, setError,
    apply: (edits, label, done = closeDialog) => {
      const wb = useDoc.getState().workbook
      rememberPivot(hit.sheetId, hit.pivot.id)
      void (async () => {
        try {
          // Asks nothing yet: a report in the way is handled below, after the dialog is gone.
          await docCall(wb, 'cmd', 'editPivot', cmd.editPivot, [hit.sheetId, hit.pivot.id, modernize(hit.pivot, edits), { label }])
          setError('')
          done()
        } catch (e) {
          const text = e instanceof Error ? e.message : String(e)
          if (!/already data in/.test(text)) return setError(text)
          closeDialog()
          await editPivot(edits, label, hit)
        }
      })()
      return false
    }
  }
}
const Err = ({ text }: { text: string }) => (text ? <div className="error-text" role="alert">{text}</div> : null)
const Check = (p: { label: string; on: boolean; set: (v: boolean) => void; disabled?: boolean }) => (
  <label className="check"><input type="checkbox" checked={p.on} disabled={p.disabled} onChange={(e) => p.set(e.target.checked)} /> {p.label}</label>
)
function Tabs<T extends string>({ tabs, tab, set }: { tabs: [T, string][]; tab: T; set: (t: T) => void }): React.JSX.Element {
  return (
    <div className="pv-tabs" role="tablist">
      {tabs.map(([id, label]) => <button key={id} role="tab" aria-selected={tab === id} className={`pv-tab ${tab === id ? 'active' : ''}`} onClick={() => set(id)}>{label}</button>)}
    </div>
  )
}

// ----- PivotTable Options -----
function OptionsDialog({ hit }: { hit: PivotHit }): React.JSX.Element {
  const p = hit.pivot
  const [name, setName] = useState(p.name)
  const [o, setO] = useState<PivotOptions>(p.options ?? {})
  const [auto, setAuto] = useState(!!p.autoRefresh)
  const [grand, setGrand] = useState({ rows: p.colGrandTotals !== false, cols: p.rowGrandTotals !== false })
  const [tab, setTab] = useState<'layout' | 'totals' | 'display' | 'data' | 'alt'>('layout')
  const { error, apply } = useApply(hit)
  const set = (patch: PivotOptions) => setO((x) => ({ ...x, ...patch }))
  const ok = () => {
    // Settings that say what Excel does anyway are not kept.
    const defaults: PivotOptions = { showHeaders: true, showButtons: true, autofit: true, keepFormat: true, indent: 1, filterWrap: 0, filtersOver: false, multipleFilters: false, refreshOnOpen: false, saveData: true, showDetails: true, mergeLabels: false, altText: '', altTitle: '' }
    const options = Object.fromEntries(Object.entries(o).filter(([k, v]) => v !== undefined && v !== defaults[k as keyof PivotOptions])) as PivotOptions
    return apply([
      ...(name.trim() !== p.name ? [{ op: 'rename' as const, name }] : []),
      { op: 'set', patch: { options: Object.keys(options).length ? options : undefined, autoRefresh: auto || undefined, rowGrandTotals: grand.cols ? undefined : false, colGrandTotals: grand.rows ? undefined : false } }
    ], 'PivotTable Options')
  }
  return (
    <Modal title="PivotTable Options" width={500} onOk={ok}>
      <div className="pv-options">
        <Field label="PivotTable Name:" inline><input value={name} onChange={(e) => setName(e.target.value)} spellCheck={false} /></Field>
        <Tabs tab={tab} set={setTab} tabs={[['layout', 'Layout & Format'], ['totals', 'Totals & Filters'], ['display', 'Display'], ['data', 'Data'], ['alt', 'Alt Text']]} />
        <div className="pv-options-body">
          {tab === 'layout' && (
            <>
              <Check label="Merge and center cells with labels" on={!!o.mergeLabels} set={(v) => set({ mergeLabels: v })} />
              <Field label="When in compact form, indent row labels (characters):" inline><input type="number" min={0} max={127} value={o.indent ?? 1} onChange={(e) => set({ indent: Math.max(0, Math.min(127, Math.round(Number(e.target.value) || 0))) })} /></Field>
              <Field label="Display fields in report filter area:" inline>
                <select value={o.filtersOver ? 'over' : 'down'} onChange={(e) => set({ filtersOver: e.target.value === 'over' })}><option value="down">Down, Then Over</option><option value="over">Over, Then Down</option></select>
              </Field>
              <Field label={`Report filter fields per ${o.filtersOver ? 'row' : 'column'} (0 = all):`} inline><input type="number" min={0} max={255} value={o.filterWrap ?? 0} onChange={(e) => set({ filterWrap: Math.max(0, Math.min(255, Math.round(Number(e.target.value) || 0))) })} /></Field>
              <div className="pv-section">Format</div>
              <div className="pv-opt-row"><Check label="For error values show:" on={o.errorText !== undefined} set={(v) => set({ errorText: v ? '' : undefined })} /><input aria-label="Text for errors" disabled={o.errorText === undefined} value={o.errorText ?? ''} onChange={(e) => set({ errorText: e.target.value })} /></div>
              <div className="pv-opt-row"><Check label="For empty cells show:" on={o.emptyText !== undefined} set={(v) => set({ emptyText: v ? '' : undefined })} /><input aria-label="Text for empty cells" disabled={o.emptyText === undefined} value={o.emptyText ?? ''} onChange={(e) => set({ emptyText: e.target.value })} /></div>
              <Check label="Autofit column widths on update" on={o.autofit !== false} set={(v) => set({ autofit: v })} />
              <Check label="Preserve cell formatting on update" on={o.keepFormat !== false} set={(v) => set({ keepFormat: v })} />
            </>
          )}
          {tab === 'totals' && (
            <>
              <div className="pv-section">Grand Totals</div>
              <Check label="Show grand totals for rows" on={grand.rows} set={(rows) => setGrand({ ...grand, rows })} />
              <Check label="Show grand totals for columns" on={grand.cols} set={(cols) => setGrand({ ...grand, cols })} />
              <div className="pv-section">Filters</div>
              <Check label="Allow multiple filters per field" on={!!o.multipleFilters} set={(v) => set({ multipleFilters: v })} />
            </>
          )}
          {tab === 'display' && (
            <>
              <Check label="Show expand/collapse buttons" on={o.showButtons !== false} set={(v) => set({ showButtons: v })} />
              <Check label="Display field captions and filter drop-downs" on={o.showHeaders !== false} set={(v) => set({ showHeaders: v })} />
            </>
          )}
          {tab === 'data' && (
            <>
              <Check label="Save source data with file" on={o.saveData !== false} set={(v) => set(v ? { saveData: true } : { saveData: false, refreshOnOpen: true })} />
              <Check label="Enable show details" on={o.showDetails !== false} set={(v) => set({ showDetails: v })} />
              <Check label="Refresh data when opening the file" on={!!o.refreshOnOpen} disabled={o.saveData === false} set={(v) => set({ refreshOnOpen: v })} />
              <Check label="Refresh whenever the source data changes (Mythra Ledger only)" on={auto} set={setAuto} />
            </>
          )}
          {tab === 'alt' && (
            <>
              <Field label="Title:"><input value={o.altTitle ?? ''} onChange={(e) => set({ altTitle: e.target.value })} /></Field>
              <Field label="Description:"><textarea rows={4} value={o.altText ?? ''} onChange={(e) => set({ altText: e.target.value })} /></Field>
            </>
          )}
        </div>
        <Err text={error} />
      </div>
    </Modal>
  )
}

// ----- Field Settings -----
const FNS: PivotAggregation[] = ['sum', 'count', 'average', 'max', 'min', 'product', 'countNumbers', 'stdev', 'stdevp', 'var', 'varp']
function FieldDialog({ hit, field }: { hit: PivotHit; field: string }): React.JSX.Element {
  const p = hit.pivot
  const area = (['rows', 'cols', 'filters'] as const).find((a) => p[a].some((f) => same(f.field, field)))
  const f = (area ? p[area].find((x) => same(x.field, field)) : undefined) as PivotAxisField | undefined
  const layout0 = f?.layout ?? p.layout ?? 'compact'
  const at0 = p.subtotals ?? (layout0 === 'tabular' ? 'bottom' : 'top')
  const [name, setName] = useState(f?.name ?? field)
  const [subs, setSubs] = useState<'auto' | 'none' | 'custom'>(f?.subtotals === false || at0 === 'none' ? 'none' : f?.subtotalFns?.length ? 'custom' : 'auto')
  const [fns, setFns] = useState<PivotAggregation[]>(f?.subtotalFns ?? [])
  const [layout, setLayout] = useState(layout0)
  const [top, setTop] = useState((f?.subtotalAt ?? at0) === 'top')
  const [repeat, setRepeat] = useState(!!f?.repeatLabels)
  const [blank, setBlank] = useState(!!f?.blankRow)
  const [empty, setEmpty] = useState(!!f?.showEmpty)
  const [tab, setTab] = useState<'subs' | 'layout'>('subs')
  const { error, apply } = useApply(hit)
  if (!f || !area) return <Modal title="Field Settings"><p>This field is not in the report.</p></Modal>
  const ok = (): false | void => {
    const own = name.trim() && !same(name.trim(), f.field) ? name.trim() : undefined
    if (area === 'filters') return apply([{ op: 'set', patch: { filters: p.filters.map((x) => (same(x.field, field) ? { ...x, name: own } : x)) } }], 'Field Settings')
    const patch: Partial<PivotAxisField> = {
      name: own,
      subtotals: subs === 'none' ? false : undefined,
      subtotalFns: subs === 'custom' && fns.length ? FNS.filter((x) => fns.includes(x)) : undefined,
      showEmpty: empty || undefined
    }
    if (area === 'rows') Object.assign(patch, { layout: layout === (p.layout ?? 'compact') ? undefined : layout, subtotalAt: subs === 'none' || top === (at0 === 'top') ? undefined : top ? 'top' : 'bottom', repeatLabels: (layout !== 'compact' && repeat) || undefined, blankRow: blank || undefined })
    // Subtotals switched off for the whole report come back for this field alone.
    if (p.subtotals === 'none' && subs !== 'none') {
      const where = top ? 'top' as const : 'bottom' as const
      const off = (x: PivotAxisField) => (same(x.field, field) ? x : { ...x, subtotals: false })
      return apply([{ op: 'set', patch: { subtotals: where, rows: p.rows.map(off), cols: p.cols.map(off) } }, { op: 'field', field, patch: { ...patch, subtotalAt: undefined } }], 'Field Settings')
    }
    return apply([{ op: 'field', field, patch }], 'Field Settings')
  }
  return (
    <Modal title="Field Settings" width={430} onOk={ok}>
      <div className="pv-options">
        <div className="muted">Source Name: <b>{f.field}</b></div>
        <Field label="Custom Name:"><input autoFocus value={name} onChange={(e) => setName(e.target.value)} /></Field>
        {area !== 'filters' && (
          <>
            <Tabs tab={tab} set={setTab} tabs={area === 'rows' ? [['subs', 'Subtotals & Filters'], ['layout', 'Layout & Print']] : [['subs', 'Subtotals & Filters']]} />
            <div className="pv-options-body">
              {tab === 'subs' && (
                <>
                  <div className="pv-section">Subtotals</div>
                  {([['auto', 'Automatic'], ['none', 'None'], ['custom', 'Custom']] as const).map(([v, l]) => <label key={v} className="check"><input type="radio" name="pv-subs" checked={subs === v} onChange={() => setSubs(v)} /> {l}</label>)}
                  <div className="list-box pv-fns" role="listbox" aria-multiselectable="true" aria-label="Functions" aria-disabled={subs !== 'custom'}>
                    {FNS.map((x) => <div key={x} role="option" aria-selected={fns.includes(x)} className={`list-item ${fns.includes(x) && subs === 'custom' ? 'active' : ''}`} onClick={() => { setSubs('custom'); setFns((s) => (s.includes(x) ? s.filter((y) => y !== x) : [...s, x])) }}>{x === 'countNumbers' ? 'Count Numbers' : AGG_LABELS[x]}</div>)}
                  </div>
                  <Check label="Show items with no data" on={empty} set={setEmpty} />
                </>
              )}
              {tab === 'layout' && (
                <>
                  <label className="check"><input type="radio" name="pv-form" checked={layout !== 'tabular'} onChange={() => setLayout('outline')} /> Show item labels in outline form</label>
                  <div className="pv-indent">
                    <Check label="Display labels from the next field in the same column (compact form)" on={layout === 'compact'} disabled={layout === 'tabular'} set={(v) => setLayout(v ? 'compact' : 'outline')} />
                    <Check label="Display subtotals at the top of each group" on={top} disabled={layout === 'tabular'} set={setTop} />
                  </div>
                  <label className="check"><input type="radio" name="pv-form" checked={layout === 'tabular'} onChange={() => { setLayout('tabular'); setTop(false) }} /> Show item labels in tabular form</label>
                  <Check label="Repeat item labels" on={repeat && layout !== 'compact'} disabled={layout === 'compact'} set={setRepeat} />
                  <Check label="Insert blank line after each item label" on={blank} set={setBlank} />
                </>
              )}
            </div>
          </>
        )}
        <Err text={error} />
      </div>
    </Modal>
  )
}

// ----- Grouping -----
const dateText = (n: number) => formatValue(n, n % 1 ? 'yyyy-mm-dd hh:mm:ss' : 'yyyy-mm-dd')
function serial(text: string): number | undefined {
  const v = parseInput(text).value
  return typeof v === 'number' ? v : undefined
}
function GroupingDialog({ hit, field }: { hit: PivotHit; field: string }): React.JSX.Element {
  const p = hit.pivot
  const wb = useDoc.getState().workbook
  const { value: limits } = useDocValue(() => docCall(wb, 'cmd', 'pivotGroupLimits', cmd.pivotGroupLimits, [p, field], true), [], null as ReturnType<typeof cmd.pivotGroupLimits> | null)
  if (!limits) return <Modal title="Grouping"><p role="status">Reading the data…</p></Modal>
  if (limits.kind === 'text') return <Modal title="Grouping"><p>Cannot group that selection: “{limits.base}” holds values that are neither all dates nor all numbers. Select several items to put them into a group.</p></Modal>
  return <GroupingBody hit={hit} limits={limits} />
}
function GroupingBody({ hit, limits }: { hit: PivotHit; limits: ReturnType<typeof cmd.pivotGroupLimits> }): React.JSX.Element {
  const date = limits.kind === 'date'
  const old = (hit.pivot.groups ?? []).filter((g) => g.by !== 'items' && same(g.base, limits.base))
  const first = old[0] as Extract<NonNullable<PivotDef['groups']>[number], { by: 'number' | PivotDateUnit }> | undefined
  const show = (n: number) => (date ? dateText(n) : boxNumber(n))
  const [start, setStart] = useState(show(first?.start ?? limits.start))
  const [end, setEnd] = useState(show(first?.end ?? (date ? limits.end : limits.end)))
  const [autoStart, setAutoStart] = useState(first?.start === undefined)
  const [autoEnd, setAutoEnd] = useState(first?.end === undefined)
  const [units, setUnits] = useState<PivotDateUnit[]>(old.length ? old.map((g) => g.by as PivotDateUnit) : ['months'])
  const span = limits.end - limits.start
  const [step, setStep] = useState(boxNumber(first && 'step' in first && first.step ? first.step : date ? 1 : span > 0 ? Math.max(1, 10 ** Math.floor(Math.log10(span / 2))) : 1))
  const [local, setLocal] = useState('')
  const { error, apply } = useApply(hit)
  const ok = (): false | void => {
    const read = (t: string) => (date ? serial(t) : Number.isFinite(typedNumber(t)) ? typedNumber(t) : undefined)
    const s = autoStart ? undefined : read(start)
    const e = autoEnd ? undefined : read(end)
    if ((!autoStart && s === undefined) || (!autoEnd && e === undefined)) { setLocal(date ? 'Enter a valid date.' : 'Enter a valid number.'); return false }
    if ((s ?? limits.start) >= (e ?? limits.end)) { setLocal('“Ending at” must be greater than “Starting at”.'); return false }
    setLocal('')
    const lim = { ...(s === undefined ? {} : { start: s }), ...(e === undefined ? {} : { end: e }) }
    return apply([{ op: 'group', field: limits.base, ...lim, ...(date ? { units, step: typedNumber(step) } : { step: typedNumber(step) }) }], 'Group')
  }
  return (
    <Modal title="Grouping" width={340} onOk={ok}>
      <div className="pv-options">
        <div className="pv-section">{limits.base}</div>
        <div className="pv-opt-row"><Check label="Starting at:" on={autoStart} set={setAutoStart} /><input aria-label="Starting at" value={autoStart ? show(limits.start) : start} onChange={(e) => { setAutoStart(false); setStart(e.target.value) }} /></div>
        <div className="pv-opt-row"><Check label="Ending at:" on={autoEnd} set={setAutoEnd} /><input aria-label="Ending at" value={autoEnd ? show(limits.end) : end} onChange={(e) => { setAutoEnd(false); setEnd(e.target.value) }} /></div>
        {date ? (
          <>
            <div className="pv-section">By</div>
            <div className="list-box pv-units" role="listbox" aria-multiselectable="true" aria-label="By">
              {DATE_UNITS.map((u) => <div key={u} role="option" aria-selected={units.includes(u)} className={`list-item ${units.includes(u) ? 'active' : ''}`} onClick={() => setUnits((x) => (x.includes(u) ? x.filter((y) => y !== u) : [...x, u]))}>{DATE_UNIT_LABELS[u]}</div>)}
            </div>
            <Field label="Number of days:" inline><input type="number" min={1} max={32767} value={step} disabled={units.length !== 1 || units[0] !== 'days'} onChange={(e) => setStep(e.target.value)} /></Field>
          </>
        ) : <Field label="By:" inline><input value={step} onChange={(e) => setStep(e.target.value)} /></Field>}
        <Err text={local || error} />
      </div>
    </Modal>
  )
}

// ----- Calculated Field -----
function CalcFieldDialog({ hit }: { hit: PivotHit }): React.JSX.Element {
  const [p, setP] = useState(hit.pivot)
  const fields = useFields(p)
  const [was, setWas] = useState<string | undefined>(undefined)
  const next = useMemo(() => { for (let i = 1; ; i++) if (!fields.some((f) => same(f.name, `Field${i}`))) return `Field${i}` }, [fields])
  const [name, setName] = useState<string | null>(null)
  const [formula, setFormula] = useState('= 0')
  const { error, setError, apply } = useApply({ ...hit, pivot: p })
  const shown = name ?? next
  const calcs = p.calcFields ?? []
  const add = (done?: () => void): false => {
    const foreign = foreignSigns(formula)
    if (foreign) { setError(foreign); return false }
    const value = { field: shown.trim(), agg: 'sum' as const }
    return apply([{ op: 'calcField', name: shown, formula: invariantFormula(formula), was }, ...(was === undefined ? [{ op: 'set' as const, patch: { values: [...p.values, value] } }] : [])], was === undefined ? 'Insert Calculated Field' : 'Change Calculated Field', done)
  }
  const again = () => { const now = pivotOf(hit.sheetId, hit.pivot.id); if (now) setP(now.pivot); setWas(undefined); setName(null); setFormula('= 0') }
  return (
    <Modal title="Insert Calculated Field" width={440} onOk={() => (formula.replace(/^=\s*/, '').trim() === '0' && was === undefined ? undefined : add())}>
      <div className="pv-options">
        <div className="pv-calc-head">
          <div>
            <Field label="Name:"><input value={shown} list="pv-calc-names" onChange={(e) => { const v = e.target.value; setName(v); const c = calcs.find((x) => same(x.name, v)); if (c && was === undefined) { setWas(c.name); setFormula(localFormula(`=${c.formula}`)) } }} spellCheck={false} /></Field>
            <datalist id="pv-calc-names">{calcs.map((c) => <option key={c.name} value={c.name} />)}</datalist>
            <Field label="Formula:"><input className="mono" value={formula} onChange={(e) => setFormula(e.target.value)} spellCheck={false} /></Field>
          </div>
          <div className="pv-calc-buttons">
            <button className="btn" onClick={() => add(again)}>{was === undefined ? 'Add' : 'Modify'}</button>
            <button className="btn" disabled={was === undefined} onClick={() => apply([{ op: 'removeCalcField', name: was! }], 'Delete Calculated Field', again)}>Delete</button>
          </div>
        </div>
        <div className="pv-section">Fields:</div>
        <div className="list-box pv-calc-list" role="listbox" aria-label="Fields">
          {fields.filter((f) => f.kind !== 'group').map((f) => <div key={f.name} role="option" aria-selected={false} className="list-item" title="Double-click to insert" onClick={() => { const c = calcs.find((x) => same(x.name, f.name)); if (c) { setWas(c.name); setName(c.name); setFormula(localFormula(`=${c.formula}`)) } }} onDoubleClick={() => f.name !== was && setFormula((x) => insertName(x, f.name))}>{f.name}</div>)}
        </div>
        <div className="small muted">The formula works on the sum of each field. Double-click a field to insert it.</div>
        <Err text={error} />
      </div>
    </Modal>
  )
}
const insertName = (formula: string, name: string) => `${/^=\s*0?\s*$/.test(formula) ? '=' : formula}${/[\w)\]']\s*$/.test(formula) && !/^=\s*0?\s*$/.test(formula) ? '+' : ''}${quotePivotName(name)}`

// ----- Calculated Item -----
function CalcItemDialog({ hit, field }: { hit: PivotHit; field: string }): React.JSX.Element {
  const [p, setP] = useState(hit.pivot)
  const axis = [...p.rows, ...p.cols].map((f) => f.field)
  const [of, setOf] = useState(axis.find((x) => same(x, field)) ?? axis[0] ?? '')
  const fields = useFields(p, [of])
  const items = fields.find((f) => same(f.name, of))?.items ?? []
  const mine = (p.calcItems ?? []).filter((c) => same(c.field, of))
  const next = useMemo(() => { for (let i = 1; ; i++) if (!items.some((x) => same(x.label, `Formula${i}`))) return `Formula${i}` }, [items])
  const [was, setWas] = useState<string | undefined>(undefined)
  const [name, setName] = useState<string | null>(null)
  const [formula, setFormula] = useState('= 0')
  const { error, setError, apply } = useApply({ ...hit, pivot: p })
  const shown = name ?? next
  const again = () => { const now = pivotOf(hit.sheetId, hit.pivot.id); if (now) setP(now.pivot); setWas(undefined); setName(null); setFormula('= 0') }
  const add = (done?: () => void): false => {
    const foreign = foreignSigns(formula)
    if (foreign) { setError(foreign); return false }
    return apply([{ op: 'calcItem', field: of, name: shown, formula: invariantFormula(formula), was }], was === undefined ? 'Insert Calculated Item' : 'Change Calculated Item', done)
  }
  const pick = (c: PivotCalcItem) => { setWas(c.name); setName(c.name); setFormula(localFormula(`=${c.formula}`)) }
  if (!axis.length) return <Modal title="Insert Calculated Item"><p>Add a field to Rows or Columns first. A calculated item belongs to a row or column field.</p></Modal>
  return (
    <Modal title={`Insert Calculated Item in “${of}”`} width={460} onOk={() => (formula.replace(/^=\s*/, '').trim() === '0' && was === undefined ? undefined : add())}>
      <div className="pv-options">
        <div className="pv-calc-head">
          <div>
            <Field label="Name:"><input value={shown} onChange={(e) => setName(e.target.value)} spellCheck={false} /></Field>
            <Field label="Formula:"><input className="mono" value={formula} onChange={(e) => setFormula(e.target.value)} spellCheck={false} /></Field>
          </div>
          <div className="pv-calc-buttons">
            <button className="btn" onClick={() => add(again)}>{was === undefined ? 'Add' : 'Modify'}</button>
            <button className="btn" disabled={was === undefined} onClick={() => apply([{ op: 'removeCalcItem', field: of, name: was! }], 'Delete Calculated Item', again)}>Delete</button>
          </div>
        </div>
        <div className="pv-two">
          <div>
            <div className="pv-section">Fields:</div>
            <div className="list-box pv-calc-list" role="listbox" aria-label="Fields">{axis.map((a) => <div key={a} role="option" aria-selected={same(a, of)} className={`list-item ${same(a, of) ? 'active' : ''}`} onClick={() => { setOf(a); setWas(undefined); setName(null) }}>{a}</div>)}</div>
          </div>
          <div>
            <div className="pv-section">Items:</div>
            <div className="list-box pv-calc-list" role="listbox" aria-label="Items">{items.map((x) => <div key={x.label} role="option" aria-selected={x.label === was} className={`list-item ${x.label === was ? 'active' : ''}`} title="Double-click to insert" onClick={() => { const c = mine.find((y) => same(y.name, x.label)); if (c) pick(c) }} onDoubleClick={() => x.label !== was && setFormula((t) => insertName(t, x.label))}>{x.text}{x.calc ? ' (calculated)' : ''}</div>)}</div>
          </div>
        </div>
        <div className="small muted">Double-click an item to insert it. Calculated items count in the totals.</div>
        <Err text={error} />
      </div>
    </Modal>
  )
}

// ----- Filters -----
const OPS: [PivotFilterOp, string][] = [['equals', 'equals'], ['notEquals', 'does not equal'], ['greaterThan', 'is greater than'], ['greaterThanOrEqual', 'is greater than or equal to'], ['lessThan', 'is less than'], ['lessThanOrEqual', 'is less than or equal to'], ['between', 'is between'], ['notBetween', 'is not between']]
const TEXT_OPS: [PivotLabelFilter['op'], string][] = [['beginsWith', 'begins with'], ['notBeginsWith', 'does not begin with'], ['endsWith', 'ends with'], ['notEndsWith', 'does not end with'], ['contains', 'contains'], ['notContains', 'does not contain']]
const DATE_OPS: Partial<Record<PivotFilterOp, string>> = { greaterThan: 'is after', greaterThanOrEqual: 'is after or equal to', lessThan: 'is before', lessThanOrEqual: 'is before or equal to' }

const axisOf = (p: PivotDef, field: string) => [...p.rows, ...p.cols].find((f) => same(f.field, field))
/** Without “multiple filters per field” a new filter replaces the other kinds. */
const only = (p: PivotDef, patch: Partial<PivotAxisField>): Partial<PivotAxisField> => (p.options?.multipleFilters ? patch : { labelFilter: undefined, valueFilter: undefined, hidden: undefined, ...patch })

function LabelFilterDialog({ hit, field }: { hit: PivotHit; field: string }): React.JSX.Element {
  const old = axisOf(hit.pivot, field)?.labelFilter
  const info = useFields(hit.pivot).find((f) => same(f.name, field))
  // Groups of dates are texts ("Jan"), as are manual groups.
  const date = info?.type === 'date' && !info.by
  const show = (v: string | number | undefined) => (v === undefined ? '' : typeof v === 'number' && old?.date ? dateText(v) : typeof v === 'number' ? boxNumber(v) : v)
  const [op, setOp] = useState<PivotLabelFilter['op']>(old?.op ?? 'equals')
  const [a, setA] = useState(show(old?.op === 'period' ? undefined : old?.value))
  const [b, setB] = useState(show(old?.value2))
  const [period, setPeriod] = useState(old?.op === 'period' ? String(old.value) : 'thisMonth')
  const [local, setLocal] = useState('')
  const { error, apply } = useApply(hit)
  const two = op === 'between' || op === 'notBetween'
  const ok = (): false | void => {
    let labelFilter: PivotLabelFilter
    if (op === 'period') labelFilter = { op, value: period, date: true }
    else {
      const read = (t: string): string | number | undefined => (date ? serial(t) : info?.type === 'number' && Number.isFinite(typedNumber(t)) ? typedNumber(t) : t)
      const x = read(a), y = two ? read(b) : undefined
      if (x === undefined || (two && y === undefined)) { setLocal('Enter a valid date.'); return false }
      labelFilter = { op, value: x, ...(two ? { value2: y } : {}), ...(date ? { date: true } : {}) }
    }
    return apply([{ op: 'field', field, patch: only(hit.pivot, { labelFilter }) }], 'Label Filter')
  }
  return (
    <Modal title={`${date ? 'Date' : 'Label'} Filter (${field})`} width={460} onOk={ok} footer={old && <button className="btn" onClick={() => apply([{ op: 'field', field, patch: { labelFilter: undefined } }], 'Clear Filter')}>Clear Filter</button>}>
      <div className="pv-options">
        <div>Show items for which the {date ? 'date' : 'label'}</div>
        <div className="pv-cond">
          <select autoFocus value={op} onChange={(e) => setOp(e.target.value as PivotLabelFilter['op'])} aria-label="Condition">
            {OPS.map(([v, l]) => <option key={v} value={v}>{(date && DATE_OPS[v]) || l}</option>)}
            {!date && TEXT_OPS.map(([v, l]) => <option key={v} value={v}>{l}</option>)}
            {date && <option value="period">is in the period</option>}
          </select>
          {op === 'period' ? <select value={period} onChange={(e) => setPeriod(e.target.value)} aria-label="Period">{Object.entries(DATE_PERIODS).map(([v, l]) => <option key={v} value={v}>{l}</option>)}</select>
            : <><input value={a} onChange={(e) => setA(e.target.value)} aria-label="Value" />{two && <><span>and</span><input value={b} onChange={(e) => setB(e.target.value)} aria-label="Second value" /></>}</>}
        </div>
        {!date && <div className="small muted">Use ? to represent any single character. Use * to represent any series of characters.</div>}
        <Err text={local || error} />
      </div>
    </Modal>
  )
}

function ValueFilterDialog({ hit, field }: { hit: PivotHit; field: string }): React.JSX.Element {
  const p = hit.pivot
  const f0 = axisOf(p, field)?.valueFilter
  const old = f0 && !('unit' in f0) ? f0 : undefined
  const [by, setBy] = useState(old?.by ?? 0)
  const [op, setOp] = useState<PivotFilterOp>(old?.op ?? 'greaterThan')
  const [a, setA] = useState(old ? boxNumber(old.value) : '')
  const [b, setB] = useState(old?.value2 === undefined ? '' : boxNumber(old.value2))
  const [local, setLocal] = useState('')
  const { error, apply } = useApply(hit)
  const two = op === 'between' || op === 'notBetween'
  const bad = (t: string) => !Number.isFinite(typedNumber(t))
  if (!p.values.length) return <Modal title={`Value Filter (${field})`}><p>Add a field to Values first.</p></Modal>
  const ok = (): false | void => {
    if (bad(a) || (two && bad(b))) { setLocal('Enter a number.'); return false }
    return apply([{ op: 'field', field, patch: only(p, { valueFilter: { op, by, value: typedNumber(a), ...(two ? { value2: typedNumber(b) } : {}) } }) }], 'Value Filter')
  }
  return (
    <Modal title={`Value Filter (${field})`} width={520} onOk={ok} footer={f0 && <button className="btn" onClick={() => apply([{ op: 'field', field, patch: { valueFilter: undefined } }], 'Clear Filter')}>Clear Filter</button>}>
      <div className="pv-options">
        <div>Show items for which</div>
        <div className="pv-cond">
          <select value={by} onChange={(e) => setBy(Number(e.target.value))} aria-label="Value field">{p.values.map((v, i) => <option key={i} value={i}>{valueFieldName(v)}</option>)}</select>
          <select value={op} onChange={(e) => setOp(e.target.value as PivotFilterOp)} aria-label="Condition">{OPS.map(([v, l]) => <option key={v} value={v}>{l}</option>)}</select>
          <input autoFocus value={a} onChange={(e) => setA(e.target.value)} aria-label="Value" />
          {two && <><span>and</span><input value={b} onChange={(e) => setB(e.target.value)} aria-label="Second value" /></>}
        </div>
        <Err text={local || error} />
      </div>
    </Modal>
  )
}

function TopDialog({ hit, field }: { hit: PivotHit; field: string }): React.JSX.Element {
  const p = hit.pivot
  const f0 = axisOf(p, field)?.valueFilter
  const old = f0 && 'unit' in f0 ? f0 : undefined
  const [op, setOp] = useState<'top' | 'bottom'>(old?.op ?? 'top')
  const [n, setN] = useState(String(old?.value ?? 10))
  const [unit, setUnit] = useState<'items' | 'percent' | 'sum'>(old?.unit ?? 'items')
  const [by, setBy] = useState(old?.by ?? 0)
  const [local, setLocal] = useState('')
  const { error, apply } = useApply(hit)
  if (!p.values.length) return <Modal title={`Top 10 Filter (${field})`}><p>Add a field to Values first.</p></Modal>
  const ok = (): false | void => {
    const value = Number(n)
    if (!(value > 0) || (unit === 'items' && !Number.isInteger(value)) || (unit === 'percent' && value > 100)) { setLocal(unit === 'percent' ? 'Enter a percentage from 1 to 100.' : 'Enter a number greater than 0.'); return false }
    return apply([{ op: 'field', field, patch: only(p, { valueFilter: { op, by, value, unit } satisfies PivotValueFilter }) }], 'Top 10 Filter')
  }
  return (
    <Modal title={`Top 10 Filter (${field})`} width={500} onOk={ok} footer={f0 && <button className="btn" onClick={() => apply([{ op: 'field', field, patch: { valueFilter: undefined } }], 'Clear Filter')}>Clear Filter</button>}>
      <div className="pv-options">
        <div>Show</div>
        <div className="pv-cond">
          <select value={op} onChange={(e) => setOp(e.target.value as 'top')} aria-label="Top or bottom"><option value="top">Top</option><option value="bottom">Bottom</option></select>
          <input autoFocus type="number" min={0} value={n} onChange={(e) => setN(e.target.value)} aria-label="Number" />
          <select value={unit} onChange={(e) => setUnit(e.target.value as 'items')} aria-label="Unit"><option value="items">Items</option><option value="percent">Percent</option><option value="sum">Sum</option></select>
          <span>by</span>
          <select value={by} onChange={(e) => setBy(Number(e.target.value))} aria-label="Value field">{p.values.map((v, i) => <option key={i} value={i}>{valueFieldName(v)}</option>)}</select>
        </div>
        <Err text={local || error} />
      </div>
    </Modal>
  )
}

// ----- Move, Filter Pages -----
function MoveDialog({ hit }: { hit: PivotHit }): React.JSX.Element {
  const [where, setWhere] = useState<'new' | 'existing'>('existing')
  const sheet = useDoc.getState().workbook.getSheet(hit.sheetId)
  const [ref, setRef] = useState(sheet ? `${/^\w+$/.test(sheet.name) ? sheet.name : `'${sheet.name.replace(/'/g, "''")}'`}!${formatRange({ start: hit.pivot.location, end: hit.pivot.location })}` : '')
  const [error, setError] = useState('')
  const ok = (): false | void => {
    const doc = useDoc.getState()
    let to: Parameters<typeof cmd.movePivot>[3] = { newSheet: true }
    if (where === 'existing') {
      const r = parseSheetRange(ref.trim().replace(/^=/, '').replace(/\$/g, ''))
      const s = r && (r.sheet ? doc.workbook.getSheetByName(r.sheet) : doc.workbook.getSheet(doc.activeSheetId))
      if (!r || !s) { setError('The reference isn’t valid.'); return false }
      to = { sheetId: s.id, location: r.range.start }
    }
    void tryPivot((force) => docCall(doc.workbook, 'cmd', 'movePivot', cmd.movePivot, [hit.sheetId, hit.pivot.id, to, { force }])).then((made) => {
      if (!made) return
      rememberPivot(made.sheetId, made.pivot.id)
      useDoc.getState().setActiveSheet(made.sheetId)
      const at = made.pivot.location
      selectRange({ start: at, end: at }, at)
    })
  }
  return (
    <Modal title="Move PivotTable" width={420} onOk={ok}>
      <div className="pv-create">
        <div className="pv-section">Choose where you want the PivotTable to be placed</div>
        <label className="check"><input type="radio" name="pv-move" checked={where === 'new'} onChange={() => setWhere('new')} /> New Worksheet</label>
        <label className="check"><input type="radio" name="pv-move" checked={where === 'existing'} onChange={() => setWhere('existing')} /> Existing Worksheet</label>
        <Field label="Location:"><input className="mono" value={ref} disabled={where !== 'existing'} onChange={(e) => setRef(e.target.value)} spellCheck={false} /></Field>
        <Err text={error} />
      </div>
    </Modal>
  )
}

function PagesDialog({ hit }: { hit: PivotHit }): React.JSX.Element {
  const [field, setField] = useState(hit.pivot.filters[0]?.field ?? '')
  if (!hit.pivot.filters.length) return <Modal title="Show Report Filter Pages"><p>Add a field to Filters first. A sheet is made for each of its items.</p></Modal>
  return (
    <Modal title="Show Report Filter Pages" width={360} onOk={() => {
      const wb = useDoc.getState().workbook
      void tryPivot(() => docCall(wb, 'cmd', 'showPivotPages', cmd.showPivotPages, [hit.sheetId, hit.pivot.id, field])).then((made) => made?.[0] && useUi.getState().set({ status: `Added ${made.length} sheet${made.length === 1 ? '' : 's'}` }))
    }}>
      <div className="pv-options">
        <div>Show all report filter pages of:</div>
        <div className="list-box pv-calc-list" role="listbox" aria-label="Report filters">{hit.pivot.filters.map((f) => <div key={f.field} role="option" aria-selected={field === f.field} className={`list-item ${field === f.field ? 'active' : ''}`} onClick={() => setField(f.field)}>{f.name ?? f.field}</div>)}</div>
      </div>
    </Modal>
  )
}
