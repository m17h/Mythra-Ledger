/**
 * Conditional formatting: quick rules (highlight / top-bottom), data bars,
 * colour scales, icon sets, and the rules manager.
 */
import { useState } from 'react'
import { ArrowDown, ArrowUp } from 'lucide-react'
import { newId } from '@core/model/workbook'
import { cmd } from '../host/cmd'
import type { CellStyle, ConditionalFormat, ConditionalFormatRule } from '@core/model/types'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { ColorField } from '../toolbar/ColorPalette'
import { styleCss } from '../toolbar/CellStylesButton'
import { FormatCellsDialog } from './FormatCellsDialog'
import { Field, Modal } from './Modal'
import { ctx } from '../commands/actions'
import { cfRangesText } from '../grid/cf'
import { parseRange } from '@core/model/address'
import { shownValue, storedValue } from '@core/commands/boxText'
import { foreignSigns, localFormula, referenceParts, shownReferences } from '@core/locale/formulaText'

const STYLES: [string, CellStyle][] = [
  ['Light Red Fill with Dark Red Text', { fill: { color: '#FFC7CE' }, font: { color: '#9C0006' } }],
  ['Yellow Fill with Dark Yellow Text', { fill: { color: '#FFEB9C' }, font: { color: '#9C5700' } }],
  ['Green Fill with Dark Green Text', { fill: { color: '#C6EFCE' }, font: { color: '#006100' } }],
  ['Light Red Fill', { fill: { color: '#FFC7CE' } }],
  ['Red Text', { font: { color: '#9C0006' } }],
  ['Bold', { font: { bold: true } }],
  ['Red Border', { border: { top: { style: 'thin', color: '#C00000' }, bottom: { style: 'thin', color: '#C00000' }, left: { style: 'thin', color: '#C00000' }, right: { style: 'thin', color: '#C00000' } } }]
]

const BAR_COLORS = ['#638EC6', '#63BE7B', '#FF555A', '#FFB628', '#008AEF', '#D6007B']
const SCALES: { label: string; colors: string[] }[] = [
  { label: 'Green - Yellow - Red', colors: ['#F8696B', '#FFEB84', '#63BE7B'] },
  { label: 'Red - Yellow - Green', colors: ['#63BE7B', '#FFEB84', '#F8696B'] },
  { label: 'Blue - White - Red', colors: ['#5A8AC6', '#FCFCFF', '#F8696B'] },
  { label: 'Red - White - Blue', colors: ['#F8696B', '#FCFCFF', '#5A8AC6'] },
  { label: 'White - Green', colors: ['#FCFCFF', '#63BE7B'] },
  { label: 'White - Red', colors: ['#FCFCFF', '#F8696B'] },
  { label: 'Green - White', colors: ['#63BE7B', '#FCFCFF'] },
  { label: 'Yellow - Green', colors: ['#FFEF9C', '#63BE7B'] }
]
const ICON_SETS: [string, string][] = [
  ['3Arrows', '3 Arrows (Colored)'],
  ['3ArrowsGray', '3 Arrows (Gray)'],
  ['3TrafficLights1', '3 Traffic Lights'],
  ['3Symbols', '3 Symbols (Circled)'],
  ['3Flags', '3 Flags'],
  ['3Triangles', '3 Triangles'],
  ['4Arrows', '4 Arrows'],
  ['4TrafficLights', '4 Traffic Lights'],
  ['4Rating', '4 Ratings'],
  ['5Arrows', '5 Arrows'],
  ['5Rating', '5 Ratings'],
  ['5Quarters', '5 Quarters']
]

const QUICK: Record<string, string> = {
  greaterThan: 'Greater Than',
  lessThan: 'Less Than',
  between: 'Between',
  equal: 'Equal To',
  containsText: 'Text that Contains',
  duplicateValues: 'Duplicate Values',
  top10: 'Top 10 Items',
  bottom10: 'Bottom 10 Items',
  aboveAverage: 'Above Average',
  belowAverage: 'Below Average',
  blanks: 'Blank cells',
  expression: 'Use a formula',
  dataBar: 'Data Bars',
  colorScale: 'Color Scales',
  iconSet: 'Icon Sets'
}

function addFormat(rules: ConditionalFormatRule[], label: string): void {
  const { wb, sheet, sheetId, sel } = ctx()
  const list = sheet.props.conditionalFormats
  const minP = list.reduce((m, f) => Math.min(m, f.priority), 1)
  const cf: ConditionalFormat = { id: newId('cf'), ranges: sel.ranges, rules, priority: minP - 1 }
  cmd.setSheetProps(wb, sheetId, { conditionalFormats: [...list, cf] }, { label })
}

function RuleForm({ kind, onDone }: { kind: string; onDone: () => void }): React.JSX.Element {
  const [v1, setV1] = useState('')
  const [v2, setV2] = useState('')
  const [n, setN] = useState('10')
  const [pct, setPct] = useState(false)
  const [styleIdx, setStyleIdx] = useState(0)
  const [unique, setUnique] = useState(false)
  const [barColor, setBarColor] = useState(BAR_COLORS[0])
  const [gradient, setGradient] = useState(true)
  const [scale, setScale] = useState(0)
  const [iconSet, setIconSet] = useState('3Arrows')
  const [reverse, setReverse] = useState(false)
  const [custom, setCustom] = useState<CellStyle | null>(null)
  const [formatting, setFormatting] = useState(false)
  const style = custom ?? STYLES[styleIdx][1]
  const theme = ctx().wb.theme
  const styleSel = (
    <Field label="with">
      <select value={custom ? 'custom' : styleIdx} onChange={(e) => { if (e.target.value === 'custom') setFormatting(true); else { setCustom(null); setStyleIdx(+e.target.value) } }}>
        {STYLES.map(([l], i) => <option key={i} value={i}>{l}</option>)}
        <option value="custom">Custom Format…</option>
      </select>
      {custom && <span className="row gap"><span className="cf-custom" style={styleCss({ name: '', parts: [], style: custom }, theme)}>AaBbCc</span><button type="button" className="btn" onClick={() => setFormatting(true)}>Format…</button></span>}
    </Field>
  )
  const body = (typed: string) => storedValue(typed).replace(/^=/, '')
  const submit = (): boolean => {
    const foreign = kind === 'containsText' ? undefined : foreignSigns(v1) ?? foreignSigns(v2)
    if (foreign) { void useUi.getState().showMessage('Mythra Ledger', foreign); return false }
    const label = 'Conditional formatting'
    switch (kind) {
      case 'greaterThan':
      case 'lessThan':
      case 'equal':
        if (!v1) return false
        addFormat([{ type: 'cellIs', operator: kind, values: [body(v1)], style }], label)
        break
      case 'between':
        if (!v1 || !v2) return false
        addFormat([{ type: 'cellIs', operator: 'between', values: [body(v1), body(v2)], style }], label)
        break
      case 'containsText':
        if (!v1) return false
        addFormat([{ type: 'containsText', operator: 'contains', text: v1, style }], label)
        break
      case 'duplicateValues':
        addFormat([{ type: 'duplicateValues', unique, style }], label)
        break
      case 'top10':
      case 'bottom10':
        addFormat([{ type: 'top10', rank: Math.max(1, parseInt(n, 10) || 10), percent: pct, bottom: kind === 'bottom10', style }], label)
        break
      case 'aboveAverage':
      case 'belowAverage':
        addFormat([{ type: 'aboveAverage', below: kind === 'belowAverage', style }], label)
        break
      case 'blanks':
        addFormat([{ type: 'blanks', not: unique, style }], label)
        break
      case 'expression':
        if (!v1) return false
        addFormat([{ type: 'expression', formula: body(v1), style }], label)
        break
      case 'dataBar':
        addFormat([{ type: 'dataBar', color: barColor, gradient }], label)
        break
      case 'colorScale': {
        const c = SCALES[scale].colors
        addFormat([{ type: 'colorScale', colors: c, stops: c.length === 3 ? ['min', 'percentile:50', 'max'] : ['min', 'max'] }], label)
        break
      }
      case 'iconSet':
        addFormat([{ type: 'iconSet', iconSet, reverse }], label)
        break
    }
    onDone()
    return true
  }
  if (formatting) return <FormatCellsDialog key="format" tab="fill" parts={['number', 'font', 'border', 'fill']} base={custom ?? {}} onApply={(s) => { setCustom(s); setFormatting(false); return false }} onCancel={() => { setFormatting(false); return false }} />
  return (
    <Modal key="rule" title={QUICK[kind] ?? 'New Formatting Rule'} width={440} onOk={submit}>
      {(kind === 'greaterThan' || kind === 'lessThan' || kind === 'equal') && (
        <>
          <div>Format cells that are {QUICK[kind].toUpperCase()}:</div>
          <input autoFocus value={v1} onChange={(e) => setV1(e.target.value)} placeholder="value or =formula" />
          {styleSel}
        </>
      )}
      {kind === 'between' && (
        <>
          <div>Format cells that are BETWEEN:</div>
          <div className="row gap">
            <input autoFocus value={v1} onChange={(e) => setV1(e.target.value)} /> and <input value={v2} onChange={(e) => setV2(e.target.value)} />
          </div>
          {styleSel}
        </>
      )}
      {kind === 'containsText' && (
        <>
          <div>Format cells that contain the text:</div>
          <input autoFocus value={v1} onChange={(e) => setV1(e.target.value)} />
          {styleSel}
        </>
      )}
      {kind === 'duplicateValues' && (
        <>
          <Field label="Format cells that contain:" inline>
            <select value={unique ? 'u' : 'd'} onChange={(e) => setUnique(e.target.value === 'u')}>
              <option value="d">Duplicate</option>
              <option value="u">Unique</option>
            </select>
          </Field>
          {styleSel}
        </>
      )}
      {(kind === 'top10' || kind === 'bottom10') && (
        <>
          <div className="row gap">
            Format cells that rank in the {kind === 'top10' ? 'TOP' : 'BOTTOM'}:
            <input autoFocus type="number" min={1} value={n} onChange={(e) => setN(e.target.value)} style={{ width: 70 }} />
            <label className="check"><input type="checkbox" checked={pct} onChange={(e) => setPct(e.target.checked)} /> %</label>
          </div>
          {styleSel}
        </>
      )}
      {(kind === 'aboveAverage' || kind === 'belowAverage') && (
        <>
          <div>Format cells that are {kind === 'aboveAverage' ? 'ABOVE' : 'BELOW'} AVERAGE:</div>
          {styleSel}
        </>
      )}
      {kind === 'blanks' && (
        <>
          <Field label="Format cells that are:" inline>
            <select value={unique ? 'n' : 'b'} onChange={(e) => setUnique(e.target.value === 'n')}>
              <option value="b">Blank</option>
              <option value="n">Not blank</option>
            </select>
          </Field>
          {styleSel}
        </>
      )}
      {kind === 'expression' && (
        <>
          <div>Format values where this formula is true (relative to the top-left cell of the selection):</div>
          <input autoFocus className="mono" value={v1} onChange={(e) => setV1(e.target.value)} placeholder="=$B2>100" />
          {styleSel}
        </>
      )}
      {kind === 'dataBar' && (
        <>
          <div className="swatch-row">
            {BAR_COLORS.map((c) => (
              <button key={c} className={`cf-bar-swatch ${barColor === c ? 'active' : ''}`} aria-label={c} onClick={() => setBarColor(c)}>
                <span style={{ background: gradient ? `linear-gradient(90deg, ${c}, #fff)` : c }} />
              </button>
            ))}
            <ColorField label="Bar color" value={barColor} onChange={(c) => c && setBarColor(c)} />
          </div>
          <label className="check"><input type="checkbox" checked={gradient} onChange={(e) => setGradient(e.target.checked)} /> Gradient fill</label>
        </>
      )}
      {kind === 'colorScale' && (
        <div className="list-box" style={{ height: 180 }}>
          {SCALES.map((s, i) => (
            <div key={i} className={`list-item ${scale === i ? 'active' : ''}`} onClick={() => setScale(i)}>
              <span className="cf-scale" style={{ background: `linear-gradient(90deg, ${s.colors.join(',')})` }} /> {s.label}
            </div>
          ))}
        </div>
      )}
      {kind === 'iconSet' && (
        <>
          <Field label="Icon style:">
            <select value={iconSet} onChange={(e) => setIconSet(e.target.value)}>
              {ICON_SETS.map(([id, l]) => <option key={id} value={id}>{l}</option>)}
            </select>
          </Field>
          <label className="check"><input type="checkbox" checked={reverse} onChange={(e) => setReverse(e.target.checked)} /> Reverse icon order</label>
        </>
      )}
    </Modal>
  )
}

function describe(rule: ConditionalFormatRule): string {
  switch (rule.type) {
    case 'cellIs': return `Cell value ${rule.operator} ${rule.values.map((v) => shownValue(v)).join(' and ')}`
    case 'expression': return `Formula: ${localFormula('=' + rule.formula)}`
    case 'containsText': return `Cell value ${rule.operator} “${rule.text}”`
    case 'top10': return `${rule.bottom ? 'Bottom' : 'Top'} ${rule.rank}${rule.percent ? '%' : ''}`
    case 'aboveAverage': return rule.below ? 'Below average' : 'Above average'
    case 'duplicateValues': return rule.unique ? 'Unique values' : 'Duplicate values'
    case 'blanks': return rule.not ? 'No blanks' : 'Blanks'
    case 'colorScale': return `Graded color scale (${rule.colors.length} colors)`
    case 'dataBar': return 'Data bar'
    case 'iconSet': return `Icon set ${rule.iconSet}`
  }
  return 'Rule'
}

function Manager({ onNew }: { onNew: () => void }): React.JSX.Element {
  const wb = useDoc((s) => s.workbook)
  const sheetId = useDoc((s) => s.activeSheetId)
  useDoc((s) => s.version)
  const sheet = wb.getSheet(sheetId)!
  const list = [...sheet.props.conditionalFormats].sort((a, b) => a.priority - b.priority)
  const [sel, setSel] = useState<string | null>(list[0]?.id ?? null)
  const save = (next: ConditionalFormat[], label: string) => cmd.setSheetProps(wb, sheetId, { conditionalFormats: next }, { label })
  const move = (dir: -1 | 1) => {
    const i = list.findIndex((f) => f.id === sel)
    const j = i + dir
    if (i < 0 || j < 0 || j >= list.length) return
    const reordered = [...list]
    ;[reordered[i], reordered[j]] = [reordered[j], reordered[i]]
    save(reordered.map((f, k) => ({ ...f, priority: k + 1 })), 'Reorder rules')
  }
  return (
    <Modal title="Conditional Formatting Rules Manager" width={620}>
      <div className="row gap">
        <button className="btn" onClick={onNew}>New Rule…</button>
        <button className="btn" disabled={!sel} onClick={() => save(list.filter((f) => f.id !== sel), 'Delete rule')}>Delete Rule</button>
        <button className="icon-btn" aria-label="Move rule up" title="Move up" disabled={!sel || list[0]?.id === sel} onClick={() => move(-1)}><ArrowUp size={14} /></button>
        <button className="icon-btn" aria-label="Move rule down" title="Move down" disabled={!sel || list.at(-1)?.id === sel} onClick={() => move(1)}><ArrowDown size={14} /></button>
      </div>
      <table className="dlg-table selectable">
        <thead><tr><th>Rule (applied in order shown)</th><th>Applies to</th><th>Stop If True</th></tr></thead>
        <tbody>
          {list.length === 0 && <tr><td colSpan={3} className="muted">No rules on this sheet.</td></tr>}
          {list.map((f) => (
            <tr key={f.id} className={f.id === sel ? 'active' : ''} onClick={() => setSel(f.id)}>
              <td>{f.rules.map(describe).join('; ')}</td>
              <td>
                <input
                  className="mono"
                  defaultValue={shownReferences(cfRangesText(f))}
                  aria-label="Applies to"
                  onBlur={(e) => {
                    const ranges = referenceParts(e.target.value).map((t) => parseRange(t.replace(/\$/g, '').trim())).filter((r): r is NonNullable<typeof r> => !!r)
                    if (ranges.length) save(list.map((x) => (x.id === f.id ? { ...x, ranges } : x)), 'Edit rule')
                  }}
                />
              </td>
              <td>
                <input type="checkbox" checked={!!f.stopIfTrue} aria-label="Stop if true" onChange={(e) => save(list.map((x) => (x.id === f.id ? { ...x, stopIfTrue: e.target.checked } : x)), 'Edit rule')} />
              </td>
            </tr>
          ))}
        </tbody>
      </table>
    </Modal>
  )
}

export function ConditionalDialog({ preset }: { preset?: string }): React.JSX.Element {
  const [kind, setKind] = useState<string | null>(preset && preset !== 'manage' && preset !== 'new' ? preset : null)
  const [choosing, setChoosing] = useState(preset === 'new')
  if (kind) return <RuleForm kind={kind} onDone={() => useUi.getState().closeDialog()} />
  if (choosing) {
    return (
      <Modal title="New Formatting Rule" width={420}>
        <div>Select a Rule Type:</div>
        <div className="list-box" style={{ height: 260 }}>
          {Object.entries(QUICK).map(([id, label]) => (
            <div key={id} className="list-item" onClick={() => setKind(id)}>
              {label}
            </div>
          ))}
        </div>
      </Modal>
    )
  }
  return <Manager onNew={() => setChoosing(true)} />
}
