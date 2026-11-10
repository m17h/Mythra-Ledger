/**
 * Format Cells dialog: Number (custom codes + live preview), Alignment, Font, Border, Fill, Protection.
 */
import { useMemo, useState } from 'react'
import * as cmd from '@core/commands'
import type { BorderEdge, BorderStyle, CellStyle } from '@core/model/types'
import { formatCellValue } from '@core/format'
import { Field, Modal } from './Modal'
import { ctx, formatSelection } from '../commands/actions'
import { ColorPalette, STANDARD_COLORS } from '../toolbar/controls'
import type { DialogState } from '../state/ui'

type Tab = NonNullable<Extract<DialogState, { type: 'formatCells' }>['tab']>

const CATEGORIES: { id: string; label: string; formats: string[] }[] = [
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

function categoryOf(fmt: string): string {
  for (const c of CATEGORIES) if (c.formats.includes(fmt)) return c.id
  return 'custom'
}

const BORDER_STYLES: BorderStyle[] = ['hair', 'dotted', 'dashDotDot', 'dashDot', 'dashed', 'thin', 'mediumDashDotDot', 'slantDashDot', 'mediumDashDot', 'mediumDashed', 'medium', 'thick', 'double']
type EdgeKey = 'top' | 'bottom' | 'left' | 'right' | 'insideH' | 'insideV' | 'diagonal'
type EdgeState = BorderEdge | null | undefined // undefined = unchanged, null = remove

const FONTS = ['Calibri', 'Aptos', 'Arial', 'Cambria', 'Consolas', 'Courier New', 'Georgia', 'Helvetica', 'Segoe UI', 'Tahoma', 'Times New Roman', 'Trebuchet MS', 'Verdana']

export function FormatCellsDialog({ tab: initialTab }: { tab?: Tab }): React.JSX.Element {
  const { wb, sheet, sheetId, sel } = ctx()
  const a = sel.active
  const base = wb.styles.get(sheet.styleIdAt(a.row, a.col))
  const sample = sheet.getValue(a.row, a.col)
  const [tab, setTab] = useState<Tab>(initialTab ?? 'number')
  const [patch, setPatch] = useState<CellStyle>({})
  const merged = useMemo((): CellStyle => ({ ...base, ...patch, font: { ...base.font, ...patch.font }, alignment: { ...base.alignment, ...patch.alignment }, fill: patch.fill === undefined ? base.fill : patch.fill, protection: { ...base.protection, ...patch.protection } }), [base, patch])
  const fmt = patch.numberFormat ?? base.numberFormat ?? 'General'
  const [cat, setCat] = useState(categoryOf(fmt))
  const [mergeCells, setMergeCells] = useState<boolean | undefined>(undefined)
  const [edges, setEdges] = useState<Record<EdgeKey, EdgeState>>({ top: undefined, bottom: undefined, left: undefined, right: undefined, insideH: undefined, insideV: undefined, diagonal: undefined })
  const [lineStyle, setLineStyle] = useState<BorderStyle>('thin')
  const [lineColor, setLineColor] = useState('#000000')
  const multi = sel.ranges.some((r) => r.start.row !== r.end.row || r.start.col !== r.end.col)
  const isMerged = !!sheet.mergeAt(a.row, a.col)

  const set = (p: CellStyle) => setPatch((x) => ({ ...x, ...p, font: p.font ? { ...x.font, ...p.font } : x.font, alignment: p.alignment ? { ...x.alignment, ...p.alignment } : x.alignment, protection: p.protection ? { ...x.protection, ...p.protection } : x.protection }))

  const preview = useMemo(() => {
    try {
      const v = sample === null ? (cat === 'text' ? 'Text' : 1234.5678) : sample
      return formatCellValue(v, fmt)
    } catch (err) {
      return { text: `Invalid format: ${err instanceof Error ? err.message : ''}`, align: 'left' as const }
    }
  }, [sample, fmt, cat])

  const apply = () => {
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
        if (edges.diagonal !== undefined) cmd.formatRange(wb, sheetId, r, { border: { diagonal: edges.diagonal ?? undefined } as CellStyle['border'] })
      }
    })
  }

  const edgeOn = (k: EdgeKey): boolean => {
    const e = edges[k]
    if (e !== undefined) return !!e
    if (k === 'insideH' || k === 'insideV') return false
    return !!base.border?.[k as 'top']
  }
  const toggleEdge = (k: EdgeKey) => setEdges((x) => ({ ...x, [k]: edgeOn(k) ? null : { style: lineStyle, color: lineColor } }))
  const presetEdges = (p: 'none' | 'outline' | 'inside') => {
    const e = { style: lineStyle, color: lineColor }
    if (p === 'none') setEdges({ top: null, bottom: null, left: null, right: null, insideH: null, insideV: null, diagonal: null })
    else if (p === 'outline') setEdges((x) => ({ ...x, top: e, bottom: e, left: e, right: e }))
    else setEdges((x) => ({ ...x, insideH: e, insideV: e }))
  }

  const tabs: [Tab, string][] = [['number', 'Number'], ['alignment', 'Alignment'], ['font', 'Font'], ['border', 'Border'], ['fill', 'Fill'], ['protection', 'Protection']]
  const al = merged.alignment ?? {}
  const f = merged.font ?? {}
  const edgeCss = (k: EdgeKey) => (edgeOn(k) ? `2px solid ${(edges[k] as BorderEdge | undefined)?.color ?? base.border?.[k as 'top']?.color ?? '#000'}` : '1px dashed #ccc')

  return (
    <Modal title="Format Cells" width={600} onOk={apply}>
      <div className="tabs-row">
        {tabs.map(([id, label]) => (
          <button key={id} className={`tab ${tab === id ? 'active' : ''}`} onClick={() => setTab(id)}>{label}</button>
        ))}
      </div>
      <div className="fc-body">
        {tab === 'number' && (
          <div className="fc-number">
            <div className="list-box fc-cats">
              {CATEGORIES.map((c) => (
                <div key={c.id} className={`list-item ${cat === c.id ? 'active' : ''}`} onClick={() => { setCat(c.id); if (c.formats[0]) set({ numberFormat: c.formats[c.id === 'number' || c.id === 'currency' ? 1 : 0] }) }}>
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
                <input className="mono" value={fmt} onChange={(e) => { set({ numberFormat: e.target.value }); setCat('custom') }} aria-label="Format code" />
              </Field>
              <div className="list-box" style={{ height: 170 }}>
                {(cat === 'custom' ? CATEGORIES.flatMap((c) => c.formats) : CATEGORIES.find((c) => c.id === cat)?.formats ?? []).map((code) => (
                  <div key={code} className={`list-item mono ${code === fmt ? 'active' : ''}`} onClick={() => set({ numberFormat: code })}>
                    {code}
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
            <label className="check"><input type="checkbox" checked={mergeCells ?? isMerged} disabled={!multi && !isMerged} onChange={(e) => setMergeCells(e.target.checked)} /> Merge cells</label>
            <label className="check"><input type="checkbox" checked={al.textRotation === 255} onChange={(e) => set({ alignment: { textRotation: e.target.checked ? 255 : undefined } })} /> Vertical text</label>
          </div>
        )}
        {tab === 'font' && (
          <div className="grid2">
            <Field label="Font:">
              <input list="fc-fonts" value={f.name ?? wb.props.defaultFont.name} onChange={(e) => set({ font: { name: e.target.value } })} />
              <datalist id="fc-fonts">{FONTS.map((n) => <option key={n} value={n} />)}</datalist>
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
            <Field label="Color:">
              <div className="swatch-row">
                <button className={`cp-swatch auto ${!f.color ? 'active' : ''}`} title="Automatic" onClick={() => set({ font: { color: undefined } })}>A</button>
                {['#000000', '#FFFFFF', '#7F7F7F', ...STANDARD_COLORS].map((c) => (
                  <button key={c} className={`cp-swatch ${f.color === c ? 'active' : ''}`} style={{ background: c }} aria-label={c} onClick={() => set({ font: { color: c } })} />
                ))}
                <input type="color" aria-label="Custom font color" value={f.color ?? '#000000'} onChange={(e) => set({ font: { color: e.target.value.toUpperCase() } })} />
              </div>
            </Field>
            <div>
              <label className="check"><input type="checkbox" checked={!!f.strike} onChange={(e) => set({ font: { strike: e.target.checked || undefined } })} /> Strikethrough</label>
              <label className="check"><input type="checkbox" checked={f.vertAlign === 'superscript'} onChange={(e) => set({ font: { vertAlign: e.target.checked ? 'superscript' : undefined } })} /> Superscript</label>
              <label className="check"><input type="checkbox" checked={f.vertAlign === 'subscript'} onChange={(e) => set({ font: { vertAlign: e.target.checked ? 'subscript' : undefined } })} /> Subscript</label>
            </div>
            <fieldset className="box" style={{ gridColumn: '1 / span 2' }}>
              <legend>Preview</legend>
              <div className="fc-sample" style={{ fontFamily: `"${f.name ?? wb.props.defaultFont.name}"`, fontSize: `${Math.min(36, f.size ?? 11)}pt`, fontWeight: f.bold ? 'bold' : undefined, fontStyle: f.italic ? 'italic' : undefined, textDecoration: [f.underline ? 'underline' : '', f.strike ? 'line-through' : ''].join(' ') || undefined, color: f.color }}>
                AaBbCcYyZz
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
                    <span className="line-sample" style={{ borderTop: `${s === 'thick' ? 3 : s.startsWith('medium') ? 2 : s === 'double' ? 3 : 1}px ${s === 'double' ? 'double' : /dot/i.test(s) || s === 'hair' ? 'dotted' : /dash/i.test(s) ? 'dashed' : 'solid'} #000` }} />
                  </div>
                ))}
              </div>
              <Field label="Color:">
                <input type="color" value={lineColor} onChange={(e) => setLineColor(e.target.value.toUpperCase())} />
              </Field>
            </div>
            <div className="fc-border-right">
              <div className="row gap">
                <button className="btn" onClick={() => presetEdges('none')}>None</button>
                <button className="btn" onClick={() => presetEdges('outline')}>Outline</button>
                <button className="btn" disabled={!multi} onClick={() => presetEdges('inside')}>Inside</button>
              </div>
              <div className="border-preview">
                <button className="edge-btn top" aria-pressed={edgeOn('top')} onClick={() => toggleEdge('top')}>Top</button>
                <div className="row">
                  <button className="edge-btn left" aria-pressed={edgeOn('left')} onClick={() => toggleEdge('left')}>Left</button>
                  <div className="border-box" style={{ borderTop: edgeCss('top'), borderBottom: edgeCss('bottom'), borderLeft: edgeCss('left'), borderRight: edgeCss('right') }}>
                    {multi && <div className="border-inside-h" style={{ borderTop: edgeCss('insideH') }} />}
                    {multi && <div className="border-inside-v" style={{ borderLeft: edgeCss('insideV') }} />}
                    <span>Text</span>
                  </div>
                  <button className="edge-btn right" aria-pressed={edgeOn('right')} onClick={() => toggleEdge('right')}>Right</button>
                </div>
                <div className="row gap">
                  <button className="edge-btn bottom" aria-pressed={edgeOn('bottom')} onClick={() => toggleEdge('bottom')}>Bottom</button>
                  {multi && <button className="edge-btn" aria-pressed={edgeOn('insideH')} onClick={() => toggleEdge('insideH')}>Inside H</button>}
                  {multi && <button className="edge-btn" aria-pressed={edgeOn('insideV')} onClick={() => toggleEdge('insideV')}>Inside V</button>}
                </div>
              </div>
            </div>
          </div>
        )}
        {tab === 'fill' && (
          <div className="fc-fill">
            <ColorPalette noneLabel="No Color" onPick={(c) => setPatch((x) => ({ ...x, fill: c ? { color: c } : undefined }))} />
            <fieldset className="box">
              <legend>Sample</legend>
              <div className="fc-fill-sample" style={{ background: merged.fill?.color ?? '#fff' }} />
            </fieldset>
          </div>
        )}
        {tab === 'protection' && (
          <div>
            <label className="check block"><input type="checkbox" checked={merged.protection?.locked !== false} onChange={(e) => set({ protection: { locked: e.target.checked ? undefined : false } })} /> Locked</label>
            <label className="check block"><input type="checkbox" checked={!!merged.protection?.hidden} onChange={(e) => set({ protection: { hidden: e.target.checked || undefined } })} /> Hidden</label>
            <p className="muted small">Locking cells or hiding formulas has no effect until you protect the worksheet (View tab, Protect Sheet).</p>
          </div>
        )}
      </div>
    </Modal>
  )
}
