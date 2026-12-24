/** Move Chart and Save Chart Template. */
import { useState } from 'react'
import { newId } from '@core/model/workbook'
import { templateOf } from '@core/charts/presets'
import { Field, Modal, closeDialog } from '../dialogs/Modal'
import { chartsCmd } from '../host/cmd'
import { docCall } from '../host/route'
import { useDoc } from '../state/doc'
import { showChart } from './chartActions'
import { deleteTemplate, saveTemplate, useTemplates } from './templates'

export function MoveChartDialog({ sheetId, chartId }: { sheetId: string; chartId: string }): React.JSX.Element {
  const wb = useDoc((s) => s.workbook), from = wb.getSheet(sheetId), chart = from?.props.charts.find((c) => c.id === chartId)
  const sheets = wb.sheets.filter((s) => !s.props.chartSheet && !s.props.hidden)
  const [where, setWhere] = useState<'new' | 'object'>(from?.props.chartSheet ? 'object' : 'new')
  const [name, setName] = useState(() => chartsCmd.uniqueChartSheetName(wb)), [target, setTarget] = useState(sheets.some((s) => s.id === sheetId) ? sheetId : sheets[0]?.id ?? '')
  const [error, setError] = useState('')
  if (!from || !chart) return <Modal title="Move Chart"><p>The chart no longer exists.</p></Modal>
  const ok = async () => {
    const at = newId('sheet')
    if (where === 'object' && target === sheetId) return closeDialog()
    if (where === 'new' && from.props.chartSheet && name === from.name) return closeDialog()
    try {
      // A chart from a chart sheet gets the usual place and size.
      const anchor = from.props.chartSheet ? { from: { row: 1, col: 1, dx: 0, dy: 0 }, to: { row: 19, col: 10, dx: 0, dy: 0 } } : chart.anchor
      const made = await docCall(wb, 'charts', 'moveChart', chartsCmd.moveChart, [sheetId, chartId, where === 'new' ? { newSheet: name.trim(), id: at } : { sheetId: target, anchor }])
      closeDialog()
      showChart(made.sheetId, made.id)
    } catch (e) {
      setError(e instanceof Error ? e.message : String(e))
    }
  }
  return (
    <Modal title="Move Chart" width={420} onOk={() => { void ok(); return false }}>
      <div className="move-chart">
        <p>Choose where you want the chart to be placed:</p>
        <label className="check"><input type="radio" name="mc-where" checked={where === 'new'} onChange={() => setWhere('new')} /> New sheet:</label>
        <input aria-label="Name of the new sheet" value={name} disabled={where !== 'new'} onChange={(e) => setName(e.target.value)} />
        <label className="check"><input type="radio" name="mc-where" checked={where === 'object'} disabled={!sheets.length} onChange={() => setWhere('object')} /> Object in:</label>
        <select aria-label="Sheet" value={target} disabled={where !== 'object'} onChange={(e) => setTarget(e.target.value)}>{sheets.map((s) => <option key={s.id} value={s.id}>{s.name}</option>)}</select>
      </div>
      {error && <div className="error-text" role="alert">{error}</div>}
    </Modal>
  )
}

export function ChartTemplateDialog({ sheetId, chartId }: { sheetId: string; chartId: string }): React.JSX.Element {
  const chart = useDoc.getState().workbook.getSheet(sheetId)?.props.charts.find((c) => c.id === chartId), list = useTemplates((s) => s.list)
  const [name, setName] = useState(''), [error, setError] = useState(''), taken = list.find((t) => t.name.toLowerCase() === name.trim().toLowerCase())
  if (!chart) return <Modal title="Save Chart Template"><p>The chart no longer exists.</p></Modal>
  return (
    <Modal title="Save Chart Template" width={420} okLabel={taken ? 'Replace' : 'Save'} onOk={() => {
      if (!name.trim()) { setError('Type a name for the template.'); return false }
      saveTemplate(templateOf(chart, name.trim(), taken?.id ?? newId('tpl')))
      return undefined
    }}>
      <p>The type and formatting of this chart are kept on this computer, without its data. Use the template from Insert Chart or Change Chart Type, under Templates.</p>
      <Field label="Name:"><input autoFocus value={name} maxLength={60} onChange={(e) => { setName(e.target.value); setError('') }} /></Field>
      {taken && <p className="cf-note">A template with this name exists. Saving replaces it.</p>}
      {error && <div className="error-text" role="alert">{error}</div>}
      {list.length > 0 && (
        <div className="template-list" role="list" aria-label="Saved templates">
          {list.map((t) => <div key={t.id} role="listitem"><span>{t.name}</span><button className="btn" aria-label={`Delete template ${t.name}`} onClick={() => deleteTemplate(t.id)}>Delete</button></div>)}
        </div>
      )}
    </Modal>
  )
}
