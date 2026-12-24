/**
 * Format Cells dialog: Number (custom codes + live preview), Alignment, Font, Border, Fill, Protection.
 */
import { useMemo, useState } from 'react'
import { cmd } from '../host/cmd'
import { cssFamily } from '@core/model/theme'
import type { BorderEdge, BorderStyle, CellStyle } from '@core/model/types'
import { formatCellValue } from '@core/format'
import { protectionOf } from '@core/model/protection'
import { Field, Modal } from './Modal'
import { ctx, formatSelection } from '../commands/actions'
import { ColorField } from '../toolbar/ColorPalette'
import { familyOf, fontLabel, fontOptions, fontPatch } from '../toolbar/fonts'
import { FillTab } from './FillTab'
import { applyEditFont } from '../editing/richEdit'
import { accountingCode, currencyCode, region, US } from '@core/locale/region'
import { localCode, typedCode } from '@core/locale/formulaText'
import { editingFont } from '../editing/editState'
import { useUi, type DialogState } from '../state/ui'

type Tab = NonNullable<Extract<DialogState, { type: 'formatCells' }>['tab']>

const US_CATEGORIES: { id: string; label: string; formats: string[] }[] = [
  { id: 'general', label: 'General', formats: ['General'] },
  { id: 'number', label: 'Number', formats: ['0', '0.00', '#,##0', '#,##0.00', '#,##0.00_);(#,##0.00)', '#,##0.00_);[Red](#,##0.00)', '0.00;[Red]0.00'] },
  { id: 'currency', label: 'Currency', formats: ['"$"#,##0', '"$"#,##0.00', '"$"#,##0.00_);("$"#,##0.00)', '"$"#,##0.00_);[Red]("$"#,##0.00)', '"€"#,##0.00', '"£"#,##0.00'] },
  { id: 'accounting', label: 'Accounting', formats: ['_("$"* #,##0.00_);_("$"* (#,##0.00);_("$"* "-"??_);_(@_)', '_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)', '_("$"* #,##0_);_("$"* (#,##0);_("$"* "-"_);_(@_)'] },
  { id: 'date', label: 'Date', formats: ['m/d/yyyy', 'dddd, mmmm d, yyyy', 'm/d/yy', 'mm/dd/yy', 'd-mmm', 'd-mmm-yy', 'dd-mmm-yy', 'mmm-yy', 'mmmm d, yyyy', 'yyyy-mm-dd', 'm/d/yyyy h:mm'] },
  { id: 'time', label: 'Time', formats: ['h:mm', 'h:mm AM/PM', 'h:mm:ss', 'h:mm:ss AM/PM', '[h]:mm:ss', 'mm:ss.0'] },
  { id: 'percent', label: 'Percentage', formats: ['0%', '0.0%', '0.00%'] },
  { id: 'fraction', label: 'Fraction', formats: ['# ?/?', '# ??/??', '# ???/???', '# ?/2', '# ?/4', '# ?/8', '# ??/16'] },
  { id: 'scientific', label: 'Scientific', formats: ['0.00E+00', '0.0E+00', '##0.0E+0'] },
  { id: 'text', label: 'Text', formats: ['@'] },
  { id: 'special', label: 'Special', formats: ['00000', '00000-0000', '[<=9999999]###-####;(###) ###-####', '000-00-0000'] },
  { id: 'custom', label: 'Custom', formats: [] }
]

/** The categories with the currency of the region first, and the dates and times that follow its settings. */
function categories(): typeof US_CATEGORIES {
  const r = region()
  if (r === US) return US_CATEGORIES
  const signed = (d: number) => { const c = currencyCode(d); return [c, `${c};[Red]-${c}`] }
  const extra: Record<string, string[]> = { currency: [...signed(0), ...signed(r.currency.digits || 2)], accounting: [accountingCode(), accountingCode(0)], date: ['m/d/yyyy', '[$-F800]dddd, mmmm dd, yyyy'], time: ['[$-F400]h:mm:ss AM/PM'] }
  return US_CATEGORIES.map((c) => (extra[c.id] ? { ...c, formats: [...new Set([...extra[c.id], ...c.formats])] } : c))
}

function categoryOf(fmt: string): string {
  for (const c of categories()) if (c.formats.includes(fmt)) return c.id
  return 'custom'
}

const BORDER_STYLES: BorderStyle[] = ['hair', 'dotted', 'dashDotDot', 'dashDot', 'dashed', 'thin', 'mediumDashDotDot', 'slantDashDot', 'mediumDashDot', 'mediumDashed', 'medium', 'thick', 'double']
type EdgeKey = 'top' | 'bottom' | 'left' | 'right' | 'insideH' | 'insideV' | 'up' | 'down'
type EdgeState = BorderEdge | null | undefined // undefined = unchanged, null = remove

const UNCHANGED: Record<EdgeKey, EdgeState> = { top: undefined, bottom: undefined, left: undefined, right: undefined, insideH: undefined, insideV: undefined, up: undefined, down: undefined }
const NO_FONT: CellStyle['font'] = { name: undefined, scheme: undefined, size: undefined, bold: undefined, italic: undefined, underline: undefined, strike: undefined, color: undefined, vertAlign: undefined }

export interface FormatCellsProps {
  tab?: Tab
  /** Format this instead of the selected cells (the format of a cell style); the result goes to `onApply`. */
  base?: CellStyle
  onApply?: (style: CellStyle) => void | boolean
  /** Only these tabs. */
  parts?: Tab[]
  /** Return false to keep the dialog's place open. */
  onCancel?: () => void | boolean
}

export function FormatCellsDialog({ tab: initialTab, base: given, onApply, onCancel, parts }: FormatCellsProps): React.JSX.Element {
  const { wb, sheet, sheetId, sel } = ctx()
  // While text is edited, only the font of the characters selected there.
  const [textFont] = useState(() => (given ? null : editingFont(useUi.getState().editing)))
  const a = sel.active
  const base = given ?? (textFont ? { font: textFont } : wb.styles.get(sheet.styleIdAt(a.row, a.col)))
  const sample = sheet.getValue(a.row, a.col)
  const [tab, setTab] = useState<Tab>(textFont ? 'font' : initialTab ?? 'number')
  const [patch, setPatch] = useState<CellStyle>({})
  const merged = useMemo((): CellStyle => ({ ...base, ...patch, font: { ...base.font, ...patch.font }, alignment: { ...base.alignment, ...patch.alignment }, fill: 'fill' in patch ? patch.fill : (base.fill as CellStyle['fill']), protection: { ...base.protection, ...patch.protection } }), [base, patch])
  const fmt = patch.numberFormat ?? base.numberFormat ?? 'General'
  const [cat, setCat] = useState(categoryOf(fmt))
  const [typed, setTyped] = useState<string | null>(null)
  const [mergeCells, setMergeCells] = useState<boolean | undefined>(undefined)
  const [edges, setEdges] = useState(UNCHANGED)
  const [lineStyle, setLineStyle] = useState<BorderStyle>('thin')
  const [lineColor, setLineColor] = useState<string | undefined>(undefined)
  const multi = !given && sel.ranges.some((r) => r.start.row !== r.end.row || r.start.col !== r.end.col)
  const isMerged = !!sheet.mergeAt(a.row, a.col)

  const [fontText, setFontText] = useState<string | null>(null)
  const set = (p: CellStyle) => setPatch((x) => ({ ...x, ...p, font: p.font ? { ...x.font, ...p.font } : x.font, alignment: p.alignment ? { ...x.alignment, ...p.alignment } : x.alignment, protection: p.protection ? { ...x.protection, ...p.protection } : x.protection }))

  const preview = useMemo(() => {
    try {
      const v = sample === null ? (cat === 'text' ? 'Text' : 1234.5678) : sample
      return formatCellValue(v, fmt)
    } catch (err) {
      return { text: `Invalid format: ${err instanceof Error ? err.message : ''}`, align: 'left' as const }
    }
  }, [sample, fmt, cat])

  const upOn = () => edgeOn('up'), downOn = () => edgeOn('down')
  /** Both diagonals share one line. */
  const diagonal = (): CellStyle['border'] => {
    if (!upOn() && !downOn()) return { diagonal: undefined }
    return { diagonal: (edges.up || edges.down || base.border?.diagonal) as BorderEdge, diagonalUp: upOn() || undefined, diagonalDown: downOn() || undefined }
  }

  const apply = () => {
    if (textFont) return applyEditFont(patch.font ?? {})
    if (onApply) {
      const border: NonNullable<CellStyle['border']> = { ...base.border }
      for (const k of ['top', 'bottom', 'left', 'right'] as const) if (edges[k] !== undefined) border[k] = edges[k] ?? undefined
      if (edges.up !== undefined || edges.down !== undefined) Object.assign(border, { diagonalUp: undefined, diagonalDown: undefined }, diagonal())
      const { named: _n, rich: _r, ...style } = { ...merged, border } as CellStyle
      return onApply(JSON.parse(JSON.stringify(style)) as CellStyle)
    }
    wb.transact('Format cells', () => {
      if (Object.keys(patch).length) formatSelection(patch)
      if (mergeCells !== undefined) {
        for (const r of sel.ranges) mergeCells ? cmd.mergeCells(wb, sheetId, r) : cmd.unmergeCells(wb, sheetId, r)
      }
      for (const r of sel.ranges) {
        const outer: ('top' | 'bottom' | 'left' | 'right')[] = ['top', 'bottom', 'left', 'right']
        for (const k of outer) {
          const e = edges[k]
          if (e === undefined) continue
          if (e) cmd.setBorders(wb, sheetId, r, k, e)
          else {
            const strip = k === 'top' ? { start: r.start, end: { row: r.start.row, col: r.end.col } } : k === 'bottom' ? { start: { row: r.end.row, col: r.start.col }, end: r.end } : k === 'left' ? { start: r.start, end: { row: r.end.row, col: r.start.col } } : { start: { row: r.start.row, col: r.end.col }, end: r.end }
            cmd.formatRange(wb, sheetId, strip, { border: { [k]: undefined } as CellStyle['border'] })
          }
        }
        if (edges.insideH !== undefined)
          for (let row = r.start.row; row < r.end.row; row++)
            cmd.formatRange(wb, sheetId, { start: { row, col: r.start.col }, end: { row, col: r.end.col } }, { border: { bottom: edges.insideH ?? undefined } as CellStyle['border'] })
        if (edges.insideV !== undefined)
          for (let col = r.start.col; col < r.end.col; col++)
            cmd.formatRange(wb, sheetId, { start: { row: r.start.row, col }, end: { row: r.end.row, col } }, { border: { right: edges.insideV ?? undefined } as CellStyle['border'] })
        if (edges.up !== undefined || edges.down !== undefined) cmd.formatRange(wb, sheetId, r, { border: diagonal() })
      }
    })
  }

  const edgeOn = (k: EdgeKey): boolean => {
    const e = edges[k]
    if (e !== undefined) return !!e
    if (k === 'insideH' || k === 'insideV') return false
    if (k === 'up') return !!base.border?.diagonal && (!!base.border.diagonalUp || !base.border.diagonalDown)
    if (k === 'down') return !!base.border?.diagonal && !!base.border.diagonalDown
    return !!base.border?.[k as 'top']
  }
  const toggleEdge = (k: EdgeKey) => setEdges((x) => ({ ...x, [k]: edgeOn(k) ? null : { style: lineStyle, color: lineColor } }))
  const presetEdges = (p: 'none' | 'outline' | 'inside') => {
    const e = { style: lineStyle, color: lineColor }
    if (p === 'none') setEdges({ top: null, bottom: null, left: null, right: null, insideH: null, insideV: null, up: null, down: null })
    else if (p === 'outline') setEdges((x) => ({ ...x, top: e, bottom: e, left: e, right: e }))
    else setEdges((x) => ({ ...x, insideH: e, insideV: e }))
  }

  const tabs = ([['number', 'Number'], ['alignment', 'Alignment'], ['font', 'Font'], ['border', 'Border'], ['fill', 'Fill'], ['protection', 'Protection']] as [Tab, string][]).filter(([id]) => (textFont ? id === 'font' : (!parts || parts.includes(id)) && (id !== 'protection' || !!given || !protectionOf(sheet))))
  const al = merged.alignment ?? {}
  const f = merged.font ?? {}
  const edgeColor = (k: EdgeKey) => wb.color(((edges[k] ?? (k === 'up' || k === 'down' ? base.border?.diagonal : base.border?.[k as 'top'])) as BorderEdge | undefined)?.color) ?? '#000000'
  const edgeCss = (k: EdgeKey) => (edgeOn(k) ? `2px solid ${edgeColor(k)}` : '1px dashed #ccc')
  const edgeButton = (k: EdgeKey, label: string, cls = '') => <button type="button" className={`edge-btn ${cls}`} aria-pressed={edgeOn(k)} onClick={() => toggleEdge(k)}>{label}</button>

  return (
    <Modal title="Format Cells" width={600} onOk={apply} onCancel={onCancel}>
      <div className="tabs-row">
        {tabs.map(([id, label]) => (
          <button key={id} className={`tab ${tab === id ? 'active' : ''}`} onClick={() => setTab(id)}>{label}</button>
        ))}
      </div>
      <div className="fc-body">
        {tab === 'number' && (
          <div className="fc-number">
            <div className="list-box fc-cats">
              {categories().map((c) => (
                <div key={c.id} className={`list-item ${cat === c.id ? 'active' : ''}`} onClick={() => { setCat(c.id); setTyped(null); if (c.formats[0]) set({ numberFormat: c.formats[c.id === 'number' || c.id === 'currency' ? 1 : 0] }) }}>
                  {c.label}
                </div>
              ))}
            </div>
            <div className="fc-number-right">
              <fieldset className="box">
                <legend>Sample</legend>
                <div className="fc-sample" style={{ color: preview.color }}>{preview.text || ' '}</div>
              </fieldset>
              <Field label="Type:">
                <input className="mono" value={typed ?? localCode(fmt)} onChange={(e) => { setTyped(e.target.value); set({ numberFormat: typedCode(e.target.value) }); setCat('custom') }} aria-label="Format code" />
              </Field>
              <div className="list-box" style={{ height: 170 }}>
                {(cat === 'custom' ? categories().flatMap((c) => c.formats) : categories().find((c) => c.id === cat)?.formats ?? []).map((code) => (
                  <div key={code} className={`list-item mono ${code === fmt ? 'active' : ''}`} onClick={() => { setTyped(null); set({ numberFormat: code }) }}>
                    {localCode(code)}
                  </div>
                ))}
              </div>
            </div>
          </div>
        )}
        {tab === 'alignment' && (
          <div className="grid2">
            <Field label="Horizontal:">
              <select value={al.horizontal ?? 'general'} onChange={(e) => set({ alignment: { horizontal: e.target.value as never } })}>
                {['general', 'left', 'center', 'right', 'fill', 'justify', 'centerContinuous', 'distributed'].map((h) => <option key={h} value={h}>{h === 'centerContinuous' ? 'Center Across Selection' : h[0].toUpperCase() + h.slice(1)}</option>)}
              </select>
            </Field>
            <Field label="Vertical:">
              <select value={al.vertical ?? 'bottom'} onChange={(e) => set({ alignment: { vertical: e.target.value as never } })}>
                {['top', 'middle', 'bottom', 'justify', 'distributed'].map((v) => <option key={v} value={v}>{v === 'middle' ? 'Center' : v[0].toUpperCase() + v.slice(1)}</option>)}
              </select>
            </Field>
            <Field label="Indent:">
              <input type="number" min={0} max={15} value={al.indent ?? 0} onChange={(e) => set({ alignment: { indent: Math.max(0, Math.min(15, +e.target.value)) || undefined } })} />
            </Field>
            <Field label="Orientation (degrees):">
              <input type="number" min={-90} max={90} value={al.textRotation === 255 ? 0 : al.textRotation && al.textRotation > 90 ? -(al.textRotation - 90) : (al.textRotation ?? 0)} onChange={(e) => { const d = Math.max(-90, Math.min(90, +e.target.value || 0)); set({ alignment: { textRotation: d < 0 ? 90 - d : d || undefined } }) }} />
            </Field>
            <label className="check"><input type="checkbox" checked={!!al.wrapText} onChange={(e) => set({ alignment: { wrapText: e.target.checked || undefined } })} /> Wrap text</label>
            <label className="check"><input type="checkbox" checked={!!al.shrinkToFit} onChange={(e) => set({ alignment: { shrinkToFit: e.target.checked || undefined } })} /> Shrink to fit</label>
            <label className="check"><input type="checkbox" checked={mergeCells ?? isMerged} disabled={!!given || (!multi && !isMerged)} onChange={(e) => setMergeCells(e.target.checked)} /> Merge cells</label>
            <label className="check"><input type="checkbox" checked={al.textRotation === 255} onChange={(e) => set({ alignment: { textRotation: e.target.checked ? 255 : undefined } })} /> Vertical text</label>
          </div>
        )}
        {tab === 'font' && (
          <div className="grid2">
            <Field label="Font:">
              <input list="fc-fonts" value={fontText ?? fontLabel(f, wb.theme, wb.props.defaultFont.name)} onChange={(e) => { setFontText(e.target.value); if (e.target.value.trim()) set({ font: { name: undefined, scheme: undefined, ...fontPatch(e.target.value) } }) }} onBlur={() => setFontText(null)} />
              <datalist id="fc-fonts">{fontOptions(wb.theme).map((n) => <option key={n} value={n} />)}</datalist>
            </Field>
            <Field label="Size:">
              <input type="number" min={1} max={409} value={f.size ?? wb.props.defaultFont.size} onChange={(e) => set({ font: { size: +e.target.value || undefined } })} />
            </Field>
            <Field label="Font style:">
              <select value={`${f.bold ? 'b' : ''}${f.italic ? 'i' : ''}`} onChange={(e) => set({ font: { bold: e.target.value.includes('b') || undefined, italic: e.target.value.includes('i') || undefined } })}>
                <option value="">Regular</option>
                <option value="i">Italic</option>
                <option value="b">Bold</option>
                <option value="bi">Bold Italic</option>
              </select>
            </Field>
            <Field label="Underline:">
              <select value={f.underline ?? 'none'} onChange={(e) => set({ font: { underline: e.target.value === 'none' ? undefined : (e.target.value as never) } })}>
                <option value="none">None</option>
                <option value="single">Single</option>
                <option value="double">Double</option>
                <option value="singleAccounting">Single Accounting</option>
                <option value="doubleAccounting">Double Accounting</option>
              </select>
            </Field>
            <div className="field">
              <span className="field-label">Color:</span>
              <ColorField label="Font color" value={f.color} noneLabel="Automatic" onChange={(c) => set({ font: { color: c } })} />
            </div>
            <div className="row gap wrap">
              <label className="check"><input type="checkbox" checked={!!f.strike} onChange={(e) => set({ font: { strike: e.target.checked || undefined } })} /> Strikethrough</label>
              <label className="check"><input type="checkbox" checked={f.vertAlign === 'superscript'} onChange={(e) => set({ font: { vertAlign: e.target.checked ? 'superscript' : undefined } })} /> Superscript</label>
              <label className="check"><input type="checkbox" checked={f.vertAlign === 'subscript'} onChange={(e) => set({ font: { vertAlign: e.target.checked ? 'subscript' : undefined } })} /> Subscript</label>
              <button type="button" className="btn small" onClick={() => { setFontText(null); set({ font: NO_FONT }) }}>Normal font</button>
            </div>
            <fieldset className="box" style={{ gridColumn: '1 / span 2' }}>
              <legend>Preview</legend>
              <div className="fc-sample" style={{ fontFamily: `${cssFamily(familyOf(fontLabel(f, wb.theme, wb.props.defaultFont.name)))}, sans-serif`, fontSize: `${Math.min(36, f.size ?? 11)}pt`, fontWeight: f.bold ? 'bold' : undefined, fontStyle: f.italic ? 'italic' : undefined, textDecoration: [f.underline ? 'underline' : '', f.strike ? 'line-through' : ''].join(' ') || undefined, color: wb.color(f.color) }}>
                {f.vertAlign ? <>Aa{f.vertAlign === 'superscript' ? <sup>BbCc</sup> : <sub>BbCc</sub>}YyZz</> : 'AaBbCcYyZz'}
              </div>
            </fieldset>
          </div>
        )}
        {tab === 'border' && (
          <div className="fc-border">
            <div className="fc-border-left">
              <div className="field-label">Line style:</div>
              <div className="list-box" style={{ height: 210 }}>
                {BORDER_STYLES.map((s) => (
                  <div key={s} className={`list-item ${lineStyle === s ? 'active' : ''}`} onClick={() => setLineStyle(s)} title={s}>
                    <span className="line-sample" style={{ borderTop: `${s === 'thick' ? 3 : s.startsWith('medium') ? 2 : s === 'double' ? 3 : 1}px ${s === 'double' ? 'double' : /dot/i.test(s) || s === 'hair' ? 'dotted' : /dash/i.test(s) ? 'dashed' : 'solid'} currentColor` }} />
                  </div>
                ))}
              </div>
              <div className="field">
                <span className="field-label">Color:</span>
                <ColorField label="Line color" value={lineColor} noneLabel="Automatic" onChange={setLineColor} />
              </div>
            </div>
            <div className="fc-border-right">
              <div className="row gap">
                <button className="btn" onClick={() => presetEdges('none')}>None</button>
                <button className="btn" onClick={() => presetEdges('outline')}>Outline</button>
                <button className="btn" disabled={!multi} onClick={() => presetEdges('inside')}>Inside</button>
              </div>
              <div className="border-preview">
                {edgeButton('top', 'Top', 'top')}
                <div className="row">
                  {edgeButton('left', 'Left', 'left')}
                  <div className="border-box" style={{ borderTop: edgeCss('top'), borderBottom: edgeCss('bottom'), borderLeft: edgeCss('left'), borderRight: edgeCss('right') }}>
                    {(edgeOn('up') || edgeOn('down')) && (
                      <svg className="border-diagonal" viewBox="0 0 100 100" preserveAspectRatio="none" aria-hidden="true">
                        {edgeOn('up') && <line x1="0" y1="100" x2="100" y2="0" stroke={edgeColor('up')} strokeWidth="2" vectorEffect="non-scaling-stroke" />}
                        {edgeOn('down') && <line x1="0" y1="0" x2="100" y2="100" stroke={edgeColor('down')} strokeWidth="2" vectorEffect="non-scaling-stroke" />}
                      </svg>
                    )}
                    {multi && <div className="border-inside-h" style={{ borderTop: edgeCss('insideH') }} />}
                    {multi && <div className="border-inside-v" style={{ borderLeft: edgeCss('insideV') }} />}
                    <span>Text</span>
                  </div>
                  {edgeButton('right', 'Right', 'right')}
                </div>
                <div className="row gap">
                  {edgeButton('up', 'Diagonal up')}
                  {edgeButton('bottom', 'Bottom', 'bottom')}
                  {edgeButton('down', 'Diagonal down')}
                </div>
                {multi && <div className="row gap">{edgeButton('insideH', 'Inside H')}{edgeButton('insideV', 'Inside V')}</div>}
              </div>
            </div>
          </div>
        )}
        {tab === 'fill' && <FillTab fill={merged.fill} onChange={(fill) => setPatch((x) => ({ ...x, fill }))} />}
        {tab === 'protection' && (
          <div>
            <label className="check block"><input type="checkbox" checked={merged.protection?.locked !== false} onChange={(e) => set({ protection: { locked: e.target.checked ? undefined : false } })} /> Locked</label>
            <label className="check block"><input type="checkbox" checked={!!merged.protection?.hidden} onChange={(e) => set({ protection: { hidden: e.target.checked || undefined } })} /> Hidden</label>
            <p className="muted small">Locking cells or hiding formulas has no effect until you protect the worksheet (Review tab, Protect Sheet).</p>
          </div>
        )}
      </div>
    </Modal>
  )
}
