/** Data > Data Analysis: the list of tools, and one form for each made from the fields it has. */
import { shownValue, typedNumber } from '@core/commands/boxText'
import { useState } from 'react'
import * as core from '@core/commands'
import type { AnalysisRequest, AnalysisTool, RandomDistribution } from '@core/commands'
import { rangeSize } from '@core/model/address'
import { Field, Modal } from '../dialogs/Modal'
import { errorText } from '../audit/parts'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { call, Check, Choices, Problem, Radio, refText, showSheet, usePicker, useTask } from './parts'

type Key = keyof AnalysisRequest
type FieldDef =
  | { kind: 'range'; key: 'input' | 'input2'; label: string; optional?: boolean }
  | { kind: 'number'; key: Key; label: string; value?: string; optional?: boolean }
  | { kind: 'check'; key: Key; label: string; on?: boolean }
  /** A switch with a number: the number counts when it is on. */
  | { kind: 'checkNumber'; key: Key; label: string; value: string; on?: boolean }
  | { kind: 'grouped' }
  | { kind: 'sampling' }
  | { kind: 'random' }

const range = (key: 'input' | 'input2', label: string, optional = false): FieldDef => ({ kind: 'range', key, label, optional })
const num = (key: Key, label: string, value = '', optional = false): FieldDef => ({ kind: 'number', key, label, value, optional })
const check = (key: Key, label: string, on = false): FieldDef => ({ kind: 'check', key, label, on })
const labels = check('labels', 'Labels in the first row')
const alpha = num('alpha', 'Alpha:', '0.05')
const two = [range('input', 'Variable 1 range:'), range('input2', 'Variable 2 range:'), labels]
const grouped: FieldDef = { kind: 'grouped' }

const FORMS: Record<AnalysisTool, FieldDef[]> = {
  anova1: [range('input', 'Input range:'), grouped, check('labels', 'Labels in the first row or column'), alpha],
  anova2rep: [range('input', 'Input range (with names in the first row and column):'), num('rowsPerSample', 'Rows per sample:', '2'), alpha],
  anova2: [range('input', 'Input range:'), check('labels', 'Labels in the first row and column'), alpha],
  correlation: [range('input', 'Input range:'), grouped, check('labels', 'Labels in the first row or column')],
  covariance: [range('input', 'Input range:'), grouped, check('labels', 'Labels in the first row or column')],
  descriptive: [range('input', 'Input range:'), grouped, check('labels', 'Labels in the first row or column'), check('summary', 'Summary statistics', true), { kind: 'checkNumber', key: 'confidence', label: 'Confidence level for mean (%):', value: '95' }, { kind: 'checkNumber', key: 'largest', label: 'Kth largest:', value: '1' }, { kind: 'checkNumber', key: 'smallest', label: 'Kth smallest:', value: '1' }],
  exponential: [range('input', 'Input range:'), num('damping', 'Damping factor:', '0.3'), labels, check('chart', 'Chart output'), check('standardErrors', 'Standard errors')],
  fTest: [...two, alpha],
  fourier: [range('input', 'Input range:'), labels, check('inverse', 'Inverse')],
  histogram: [range('input', 'Input range:'), range('input2', 'Bin range (optional):', true), labels, check('pareto', 'Pareto (sorted histogram)'), check('cumulative', 'Cumulative percentage'), check('chart', 'Chart output')],
  movingAverage: [range('input', 'Input range:'), num('interval', 'Interval:', '3'), labels, check('chart', 'Chart output'), check('standardErrors', 'Standard errors')],
  random: [{ kind: 'random' }],
  rank: [range('input', 'Input range:'), grouped, check('labels', 'Labels in the first row or column')],
  regression: [range('input', 'Input Y range:'), range('input2', 'Input X range:'), labels, check('constantZero', 'Constant is zero'), { kind: 'checkNumber', key: 'confidence', label: 'Confidence level (%):', value: '95' }, check('residuals', 'Residuals'), check('standardized', 'Standardized residuals'), check('residualPlots', 'Residual plots'), check('linePlots', 'Line fit plots'), check('normalPlot', 'Normal probability plots')],
  sampling: [range('input', 'Input range:'), labels, { kind: 'sampling' }],
  tPaired: [...two, num('difference', 'Hypothesized mean difference:', '0'), alpha],
  tEqual: [...two, num('difference', 'Hypothesized mean difference:', '0'), alpha],
  tUnequal: [...two, num('difference', 'Hypothesized mean difference:', '0'), alpha],
  zTest: [...two, num('difference', 'Hypothesized mean difference:', '0'), num('variance1', 'Variable 1 variance (known):'), num('variance2', 'Variable 2 variance (known):'), alpha]
}

const DISTRIBUTIONS: [RandomDistribution, string, [string, string][]][] = [
  ['uniform', 'Uniform', [['Between:', '0'], ['and:', '1']]],
  ['normal', 'Normal', [['Mean:', '0'], ['Standard deviation:', '1']]],
  ['bernoulli', 'Bernoulli', [['p value:', '0.5']]],
  ['binomial', 'Binomial', [['p value:', '0.5'], ['Number of trials:', '10']]],
  ['poisson', 'Poisson', [['Lambda:', '1']]],
  ['patterned', 'Patterned', [['From:', '1'], ['To:', '5'], ['In steps of:', '1'], ['Repeat each number:', '1'], ['Repeat the sequence:', '1']]],
  ['discrete', 'Discrete', []]
]

let lastTool: AnalysisTool = 'anova1'

export function AnalysisDialog(): React.JSX.Element {
  const [tool, setTool] = useState<AnalysisTool | null>(null), [at, setAt] = useState(() => core.ANALYSIS_TOOLS.findIndex((t) => t.id === lastTool))
  if (tool) return <ToolForm key={tool} tool={tool} back={() => setTool(null)} />
  const open = () => { lastTool = core.ANALYSIS_TOOLS[at].id; setTool(lastTool); return false }
  return (
    <Modal key="list" title="Data Analysis" width={400} modeless onOk={open}>
      <span className="field-label">Analysis tools:</span>
      <Choices autoFocus label="Analysis tools" items={core.ANALYSIS_TOOLS.map((t) => t.label)} at={at} onPick={setAt} onOpen={open} height={230} />
    </Modal>
  )
}

const number = (text: string, label: string): number => { const v = typedNumber(text); if (text.trim() === '' || !Number.isFinite(v)) throw new Error(`${label.replace(/:$/, '')}: type a number.`); return v }

function ToolForm({ tool, back }: { tool: AnalysisTool; back: () => void }): React.JSX.Element {
  const [home] = useState(() => useDoc.getState().activeSheetId), pick = usePicker(home), task = useTask(), form = FORMS[tool]
  const [text, setText] = useState<Record<string, string>>(() => {
    const out: Record<string, string> = {}, sel = useDoc.getState().selection.ranges[0], size = rangeSize(sel)
    for (const f of form) if ('value' in f && f.value !== undefined) out[f.key] = shownValue(f.value)
    if (size.rows * size.cols > 1) out.input = refText(sel, home, home)
    return out
  })
  const [on, setOn] = useState<Record<string, boolean>>(() => Object.fromEntries(form.flatMap((f) => (f.kind === 'check' || f.kind === 'checkNumber' ? [[f.key, !!f.on]] : []))))
  const [by, setBy] = useState<'columns' | 'rows'>('columns'), [where, setWhere] = useState<'sheet' | 'range'>('sheet')
  const [sampling, setSampling] = useState<'periodic' | 'random'>('periodic'), [kind, setKind] = useState<RandomDistribution>('uniform')
  const set = (k: string) => (v: string) => setText((t) => ({ ...t, [k]: v }))
  const parameters = DISTRIBUTIONS.find((d) => d[0] === kind)![2], param = (i: number) => text[`${kind}${i}`] ?? shownValue(parameters[i][1])

  const request = (): AnalysisRequest => {
    const r: Record<string, unknown> = { tool }
    for (const f of form) {
      if (f.kind === 'range') { if (text[f.key]?.trim() || !f.optional) r[f.key] = text[f.key] ?? '' }
      else if (f.kind === 'number') { if (text[f.key]?.trim() || !f.optional) r[f.key] = number(text[f.key] ?? '', f.label) }
      else if (f.kind === 'check') r[f.key] = !!on[f.key]
      else if (f.kind === 'checkNumber') { if (on[f.key]) r[f.key] = number(text[f.key] ?? '', f.label) }
      else if (f.kind === 'grouped') r.groupedBy = by
      else if (f.kind === 'sampling') { if (sampling === 'periodic') r.period = number(text.period ?? '', 'Period'); else r.samples = number(text.samples ?? '', 'Number of samples') }
      else {
        r.distribution = kind
        r.variables = number(text.variables ?? '1', 'Number of variables')
        if (kind !== 'patterned') r.count = number(text.count ?? '10', 'Number of random numbers')
        r.parameters = parameters.map(([label], i) => number(param(i), label))
        if (kind === 'discrete') r.input2 = text.input2 ?? ''
        if (text.seed?.trim()) r.seed = number(text.seed, 'Random seed')
      }
    }
    if (where === 'range') { r.output = text.output ?? ''; if (!text.output?.trim()) throw new Error('Type the cell where the output starts.') }
    else if (text.sheetName?.trim()) r.sheetName = text.sheetName.trim()
    return r as unknown as AnalysisRequest
  }
  const ok = () => task.go(async () => {
    const r = request()
    let out: { sheetId: string; range: Parameters<typeof showSheet>[1] }
    try { out = await call('runAnalysis', core.runAnalysis, [home, r]) } catch (e) {
      if (!core.isOutputInUse(e)) throw e
      task.close()
      if ((await useUi.getState().showMessage('Mythra Ledger', `${errorText(e)} Do you want to replace it?`, ['OK', 'Cancel'])) !== 'OK') return
      try { out = await call('runAnalysis', core.runAnalysis, [home, { ...r, overwrite: true }]) } catch (e2) { void useUi.getState().showMessage('Mythra Ledger', errorText(e2)); return }
    }
    showSheet(out.sheetId, out.range)
    task.close()
  })
  const numberBox = (k: string, label: string, value: string) => <Field key={k} label={label}><input value={value} onChange={(e) => set(k)(e.target.value)} /></Field>
  const ranges = form.filter((f) => f.kind === 'range'), numbers = form.filter((f) => f.kind === 'number'), checks = form.filter((f) => f.kind === 'check' || f.kind === 'checkNumber')
  return (
    <Modal title={core.ANALYSIS_TOOLS.find((t) => t.id === tool)!.label} width={460} modeless onOk={ok} footer={<><button className="btn" onClick={back}>Back</button><span className="flex" /></>}>
      {ranges.map((f, i) => f.kind === 'range' && <Field key={f.key} label={f.label}><input autoFocus={i === 0} {...pick(text[f.key] ?? '', set(f.key))} /></Field>)}
      {form.some((f) => f.kind === 'grouped') && <div className="row gap"><span className="field-label">Grouped by:</span><Radio name="an-by" value={by} onChange={setBy} options={[['columns', 'Columns'], ['rows', 'Rows']]} /></div>}
      {form.some((f) => f.kind === 'random') && (
        <div className="wi-cols">
          {numberBox('variables', 'Number of variables:', text.variables ?? '1')}
          {kind === 'patterned' ? <span /> : numberBox('count', 'Number of random numbers:', text.count ?? '10')}
          <Field label="Distribution:"><select value={kind} onChange={(e) => setKind(e.target.value as RandomDistribution)}>{DISTRIBUTIONS.map(([id, name]) => <option key={id} value={id}>{name}</option>)}</select></Field>
          {kind === 'patterned' ? <span /> : numberBox('seed', 'Random seed (optional):', text.seed ?? '')}
          {parameters.map(([label], i) => numberBox(`${kind}${i}`, label, param(i)))}
          {kind === 'discrete' && <Field label="Value and probability range:"><input {...pick(text.input2 ?? '', set('input2'))} /></Field>}
        </div>
      )}
      {numbers.length > 0 && <div className="wi-cols">{numbers.map((f) => f.kind === 'number' && numberBox(f.key, f.label, text[f.key] ?? ''))}</div>}
      {form.some((f) => f.kind === 'sampling') && (
        <fieldset className="box">
          <legend>Sampling method</legend>
          <div className="row gap"><Radio name="an-sample" value={sampling} onChange={setSampling} options={[['periodic', 'Periodic'], ['random', 'Random']]} />
            {sampling === 'periodic' ? <>Period: <input className="wi-short" aria-label="Period" value={text.period ?? ''} onChange={(e) => set('period')(e.target.value)} /></> : <>Samples: <input className="wi-short" aria-label="Number of samples" value={text.samples ?? ''} onChange={(e) => set('samples')(e.target.value)} /></>}</div>
        </fieldset>
      )}
      {checks.length > 0 && <div className="wi-cols" style={{ gap: '4px 16px' }}>{checks.map((f) => (f.kind === 'check' ? <Check key={f.key} label={f.label} checked={!!on[f.key]} onChange={(v) => setOn({ ...on, [f.key]: v })} />
        : f.kind === 'checkNumber' ? <div key={f.key} className="row gap"><Check label={f.label} checked={!!on[f.key]} onChange={(v) => setOn({ ...on, [f.key]: v })} /><input style={{ width: 52 }} aria-label={f.label} disabled={!on[f.key]} value={text[f.key] ?? ''} onChange={(e) => set(f.key)(e.target.value)} /></div> : null))}</div>}
      <fieldset className="box">
        <legend>Output</legend>
        <Radio name="an-out" value={where} onChange={setWhere} options={[['sheet', 'New sheet'], ['range', 'Output range']]} />
        {where === 'range' ? <input aria-label="Output range" {...pick(text.output ?? '', set('output'))} className="wi-box-input mono" placeholder="First cell, e.g. $H$1" /> : <input className="wi-box-input" aria-label="Name of the new sheet" value={text.sheetName ?? ''} placeholder="Sheet name (optional)" onChange={(e) => set('sheetName')(e.target.value)} />}
      </fieldset>
      <Problem text={task.error} />
    </Modal>
  )
}
