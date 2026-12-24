/**
 * Page Setup dialog (Excel): Page, Margins, Header/Footer and Sheet tabs. Edits a draft of the
 * active sheet's PrintSettings; OK applies it as one undo step.
 */
import { useMemo, useState } from 'react'
import { colToLetters, formatRange, lettersToCol, parseRange } from '@core/model/address'
import type { PrintSettings } from '@core/model/types'
import { referenceParts } from '@core/locale/formulaText'
import { region } from '@core/locale/region'
import { printCmd } from '../host/cmd'
const { replacePrintSettings } = printCmd
import { DEFAULT_MARGINS, PAPERS, marginsOf, pageSizeInches, paperOf, type Margins } from '@core/print/paper'
import { HF_PRESETS, formatHeaderFooter, headerFooterLabel, joinSections, readFields, sectionText, showFields, splitSections, type Section } from '@core/print/headerFooter'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { Modal, closeDialog } from './Modal'
import { fileNameOf } from '../print/printJob'
import '../styles/features.css'

type Tab = 'page' | 'margins' | 'headerFooter' | 'sheet'
const TABS: [Tab, string][] = [['page', 'Page'], ['margins', 'Margins'], ['headerFooter', 'Header/Footer'], ['sheet', 'Sheet']]

export function rowsSpec(t: [number, number] | undefined): string {
  return t ? (t[0] === t[1] ? `$${t[0] + 1}` : `$${t[0] + 1}:$${t[1] + 1}`) : ''
}
export function colsSpec(t: [number, number] | undefined): string {
  return t ? (t[0] === t[1] ? `$${colToLetters(t[0])}` : `$${colToLetters(t[0])}:$${colToLetters(t[1])}`) : ''
}
/** "$1:$2" / "1" → [0, 1]; null when invalid, undefined when blank. */
export function parseRowsSpec(s: string): [number, number] | undefined | null {
  const t = s.trim().replace(/^.*!/, '').replace(/\$/g, '')
  if (!t) return undefined
  const m = /^(\d+)(?::(\d+))?$/.exec(t)
  if (!m) return null
  const a = Number(m[1]) - 1, b = Number(m[2] ?? m[1]) - 1
  return a >= 0 && b >= 0 ? [Math.min(a, b), Math.max(a, b)] : null
}
export function parseColsSpec(s: string): [number, number] | undefined | null {
  const t = s.trim().replace(/^.*!/, '').replace(/\$/g, '').toUpperCase()
  if (!t) return undefined
  const m = /^([A-Z]{1,3})(?::([A-Z]{1,3}))?$/.exec(t)
  if (!m) return null
  const a = lettersToCol(m[1]), b = lettersToCol(m[2] ?? m[1])
  return [Math.min(a, b), Math.max(a, b)]
}

function Num(props: { label: string; name?: string; value: number | undefined; onChange(v: number | undefined): void; min?: number; max?: number; step?: number; blank?: string; width?: number }): React.JSX.Element {
  return (
    <label>{props.label}
      <input type="number" aria-label={props.name} min={props.min} max={props.max} step={props.step ?? 1} value={props.value ?? ''} placeholder={props.blank} style={props.width ? { width: props.width } : undefined}
        onChange={(e) => props.onChange(e.target.value === '' ? undefined : Number(e.target.value))} />
    </label>
  )
}

function HfPreview({ source, sheet, file }: { source: string | undefined; sheet: string; file: string }): React.JSX.Element {
  const s = formatHeaderFooter(source, { page: 1, pages: 1, sheet, file })
  return <div className="ps-hf-preview" aria-label="Preview"><div style={{ textAlign: 'left' }}>{sectionText(s.left)}</div><div style={{ textAlign: 'center' }}>{sectionText(s.center)}</div><div style={{ textAlign: 'right' }}>{sectionText(s.right)}</div></div>
}

type HfKey = 'header' | 'footer' | 'evenHeader' | 'evenFooter' | 'firstHeader' | 'firstFooter'
function HfEditor({ value, onChange }: { value: string | undefined; onChange(v: string): void }): React.JSX.Element {
  const [focus, setFocus] = useState<Section>('center')
  const parts = splitSections(value)
  const setPart = (k: Section, v: string) => onChange(joinSections({ ...parts, [k]: v }))
  const insert = (code: string) => setPart(focus, parts[focus] + code)
  const codes: [string, string][] = [['&P', 'Page Number'], ['&N', 'Number of Pages'], ['&D', 'Date'], ['&T', 'Time'], ['&Z&F', 'File Path'], ['&F', 'File Name'], ['&A', 'Sheet Name']]
  return (
    <div className="ps-section">
      <div className="ps-codes" role="toolbar" aria-label="Insert field">
        {codes.map(([code, label]) => <button key={code} type="button" className="btn" title={`Insert ${label}`} onMouseDown={(e) => e.preventDefault()} onClick={() => insert(code)}>{label}</button>)}
      </div>
      <div className="ps-hf-custom">
        {(['left', 'center', 'right'] as Section[]).map((k) => (
          <label key={k}>{k === 'left' ? 'Left section:' : k === 'center' ? 'Center section:' : 'Right section:'}
            <textarea value={showFields(parts[k])} onFocus={() => setFocus(k)} onChange={(e) => setPart(k, readFields(e.target.value))} spellCheck={false} />
          </label>
        ))}
      </div>
      <div className="ps-hint">Other codes: &amp;B bold, &amp;I italic, &amp;U underline, &amp;14 size, &amp;&amp; for an ampersand. Bold, size and fields are easier to set in Page Layout view.</div>
    </div>
  )
}

export function PageSetupDialog({ tab: initialTab }: { tab?: Tab }): React.JSX.Element {
  const wb = useDoc((s) => s.workbook)
  const sheetId = useDoc((s) => s.activeSheetId)
  const filePath = useDoc((s) => s.filePath)
  const sheet = wb.getSheet(sheetId) ?? wb.sheets[0]
  const [tab, setTab] = useState<Tab>(initialTab ?? 'page')
  const [d, setD] = useState<PrintSettings>(() => ({ ...(sheet.props.print ?? {}) }))
  const [area, setArea] = useState(d.printArea ? [d.printArea, ...(d.extraPrintAreas ?? [])].map(formatRange).join(region().list) : '')
  const [rows, setRows] = useState(rowsSpec(d.printTitlesRows))
  const [cols, setCols] = useState(colsSpec(d.printTitlesCols))
  const [editing, setEditing] = useState<HfKey | null>(null)
  const [error, setError] = useState('')
  const margins = marginsOf(d)
  const fit = d.fitToWidth !== undefined || d.fitToHeight !== undefined
  const patch = (p: Partial<PrintSettings>) => setD((o) => ({ ...o, ...p }))
  const setMargin = (k: keyof Margins, v: number | undefined) => patch({ margins: { ...margins, [k]: Math.max(0, Math.min(20, v ?? DEFAULT_MARGINS[k])) } })
  const file = fileNameOf(filePath)
  const hfOptions = useMemo(() => {
    const ctx = { page: 1, pages: 1, sheet: sheet.name, file }
    return HF_PRESETS.map((v) => ({ v, label: headerFooterLabel(v, ctx) }))
  }, [sheet.name, file])

  const commit = (): boolean => {
    const next: PrintSettings = { ...d }
    // Several areas separated by commas, like Excel's "A1:C10,E1:F10".
    const ranges = referenceParts(area).map((t) => parseRange(t.replace(/^.*!/, '').replace(/\$/g, '')))
    if (ranges.some((r) => !r)) { setTab('sheet'); setError(`The print area must be a range such as A1:F40 (separate several areas with “${region().list}”).`); return false }
    const valid = ranges.filter((r): r is NonNullable<typeof r> => !!r)
    next.printArea = valid[0]
    next.extraPrintAreas = valid.length > 1 ? valid.slice(1) : undefined
    const tr = parseRowsSpec(rows), tc = parseColsSpec(cols)
    if (tr === null || tc === null) { setTab('sheet'); setError('Rows to repeat use the form $1:$2; columns use $A:$B.'); return false }
    next.printTitlesRows = tr; next.printTitlesCols = tc
    if (next.scale !== undefined) next.scale = Math.max(10, Math.min(400, Math.round(next.scale)))
    replacePrintSettings(wb, sheet.id, next)
    return true
  }
  const footer = (
    <>
      <button type="button" className="btn" onClick={() => { if (commit()) { closeDialog(); useUi.getState().set({ backstage: 'print' }) } }}>Print Preview</button>
      <span style={{ flex: 1 }} />
    </>
  )
  const size = pageSizeInches(d)
  const pageBox = { w: size.width > size.height ? 110 : 85, h: size.width > size.height ? 85 : 110 }
  const hfValue = (k: HfKey) => d[k]
  const hfSelect = (k: HfKey, label: string) => (
    <div className="ps-section">
      <div className="ps-title">{label}</div>
      <HfPreview source={hfValue(k)} sheet={sheet.name} file={file} />
      <div className="ps-row">
        <select aria-label={label} value={HF_PRESETS.includes(hfValue(k) ?? '') ? hfValue(k) ?? '' : '__custom'} onChange={(e) => { if (e.target.value !== '__custom') patch({ [k]: e.target.value || undefined }) }}>
          {hfOptions.map((o) => <option key={o.v} value={o.v}>{o.label}</option>)}
          {!HF_PRESETS.includes(hfValue(k) ?? '') && <option value="__custom">{headerFooterLabel(hfValue(k), { page: 1, pages: 1, sheet: sheet.name, file })}</option>}
        </select>
        <button type="button" className="btn" aria-expanded={editing === k} onClick={() => setEditing(editing === k ? null : k)}>{editing === k ? 'Done' : `Custom ${label.replace(/^.*?(Header|Footer).*$/, '$1')}…`}</button>
      </div>
      {editing === k && <HfEditor value={hfValue(k)} onChange={(v) => patch({ [k]: v || undefined })} />}
    </div>
  )

  return (
    <Modal title="Page Setup" width={560} onOk={commit} footer={footer}>
      <div className="ps-tabs" role="tablist">
        {TABS.map(([id, label]) => <button key={id} type="button" role="tab" aria-selected={tab === id} onClick={() => { setTab(id); setError('') }}>{label}</button>)}
      </div>
      {tab === 'page' && (
        <div className="ps-pane" data-state="open" role="tabpanel" key="page">
          <fieldset className="ps-section"><legend>Orientation</legend>
            <div className="ps-row">
              <label><input type="radio" name="ps-orient" checked={d.orientation !== 'landscape'} onChange={() => patch({ orientation: undefined })} /> Portrait</label>
              <label><input type="radio" name="ps-orient" checked={d.orientation === 'landscape'} onChange={() => patch({ orientation: 'landscape' })} /> Landscape</label>
            </div>
          </fieldset>
          <fieldset className="ps-section"><legend>Scaling</legend>
            <div className="ps-row">
              <label><input type="radio" name="ps-scale" checked={!fit} onChange={() => patch({ fitToWidth: undefined, fitToHeight: undefined })} /> Adjust to:</label>
              <Num label="" name="Percent of normal size" value={fit ? undefined : d.scale ?? 100} min={10} max={400} onChange={(v) => patch({ scale: v, fitToWidth: undefined, fitToHeight: undefined })} />% normal size
            </div>
            <div className="ps-row">
              <label><input type="radio" name="ps-scale" checked={fit} onChange={() => patch({ fitToWidth: 1, fitToHeight: 1, scale: undefined })} /> Fit to:</label>
              <Num label="" name="Pages wide" value={fit ? d.fitToWidth || undefined : 1} min={1} max={32767} blank="auto" onChange={(v) => patch({ fitToWidth: v ?? 0, fitToHeight: d.fitToHeight ?? 0, scale: undefined })} />page(s) wide by
              <Num label="" name="Pages tall" value={fit ? d.fitToHeight || undefined : 1} min={1} max={32767} blank="auto" onChange={(v) => patch({ fitToHeight: v ?? 0, fitToWidth: d.fitToWidth ?? 0, scale: undefined })} />tall
            </div>
            <div className="ps-hint">Leave a box blank for “automatic” (as many pages as needed).</div>
          </fieldset>
          <div className="ps-row">
            <label>Paper size:
              <select value={String(paperOf(d).code)} onChange={(e) => patch({ paperSize: e.target.value })}>
                {PAPERS.map((p) => <option key={p.code} value={p.code}>{p.name} ({p.detail})</option>)}
              </select>
            </label>
          </div>
          <div className="ps-row">
            <label>First page number:
              <input type="text" value={d.firstPageNumber === undefined ? 'Auto' : String(d.firstPageNumber)} onFocus={(e) => e.currentTarget.select()} onChange={(e) => { const n = parseInt(e.target.value, 10); patch({ firstPageNumber: Number.isFinite(n) ? n : undefined }) }} style={{ width: 70 }} />
            </label>
          </div>
        </div>
      )}
      {tab === 'margins' && (
        <div className="ps-pane" data-state="open" role="tabpanel" key="margins">
          <div className="ps-margins">
            <span />
            <Num label="Top:" value={margins.top} step={0.05} min={0} onChange={(v) => setMargin('top', v)} />
            <Num label="Header:" value={margins.header} step={0.05} min={0} onChange={(v) => setMargin('header', v)} />
            <Num label="Left:" value={margins.left} step={0.05} min={0} onChange={(v) => setMargin('left', v)} />
            <div className="ps-margin-page" style={{ width: pageBox.w, height: pageBox.h }} aria-hidden="true">
              <i style={{ left: `${(margins.left / size.width) * 100}%`, right: `${(margins.right / size.width) * 100}%`, top: `${(margins.top / size.height) * 100}%`, bottom: `${(margins.bottom / size.height) * 100}%` }} />
            </div>
            <Num label="Right:" value={margins.right} step={0.05} min={0} onChange={(v) => setMargin('right', v)} />
            <span />
            <Num label="Bottom:" value={margins.bottom} step={0.05} min={0} onChange={(v) => setMargin('bottom', v)} />
            <Num label="Footer:" value={margins.footer} step={0.05} min={0} onChange={(v) => setMargin('footer', v)} />
          </div>
          <div className="ps-hint">Margins are in inches.</div>
          <fieldset className="ps-section"><legend>Center on page</legend>
            <div className="ps-row">
              <label><input type="checkbox" checked={!!d.centerHorizontally} onChange={(e) => patch({ centerHorizontally: e.target.checked || undefined })} /> Horizontally</label>
              <label><input type="checkbox" checked={!!d.centerVertically} onChange={(e) => patch({ centerVertically: e.target.checked || undefined })} /> Vertically</label>
            </div>
          </fieldset>
        </div>
      )}
      {tab === 'headerFooter' && (
        <div className="ps-pane" data-state="open" role="tabpanel" key="hf">
          {hfSelect('header', 'Header')}
          {hfSelect('footer', 'Footer')}
          <div className="ps-row">
            <label><input type="checkbox" checked={!!d.differentOddEven} onChange={(e) => patch({ differentOddEven: e.target.checked || undefined })} /> Different odd and even pages</label>
            <label><input type="checkbox" checked={!!d.differentFirst} onChange={(e) => patch({ differentFirst: e.target.checked || undefined })} /> Different first page</label>
          </div>
          <div className="ps-row">
            <label><input type="checkbox" checked={d.hfScaleWithDoc !== false} onChange={(e) => patch({ hfScaleWithDoc: e.target.checked ? undefined : false })} /> Scale with document</label>
            <label><input type="checkbox" checked={d.hfAlignWithMargins !== false} onChange={(e) => patch({ hfAlignWithMargins: e.target.checked ? undefined : false })} /> Align with page margins</label>
          </div>
          {d.differentOddEven && <>{hfSelect('evenHeader', 'Even Page Header')}{hfSelect('evenFooter', 'Even Page Footer')}</>}
          {d.differentFirst && <>{hfSelect('firstHeader', 'First Page Header')}{hfSelect('firstFooter', 'First Page Footer')}</>}
        </div>
      )}
      {tab === 'sheet' && (
        <div className="ps-pane" data-state="open" role="tabpanel" key="sheet">
          <div className="ps-row"><label>Print area: <input type="text" value={area} placeholder="e.g. A1:F40" onChange={(e) => { setArea(e.target.value); setError('') }} style={{ width: 160 }} /></label></div>
          <fieldset className="ps-section"><legend>Print titles</legend>
            <div className="ps-row"><label>Rows to repeat at top: <input type="text" value={rows} placeholder="$1:$1" onChange={(e) => { setRows(e.target.value); setError('') }} style={{ width: 110 }} /></label></div>
            <div className="ps-row"><label>Columns to repeat at left: <input type="text" value={cols} placeholder="$A:$A" onChange={(e) => { setCols(e.target.value); setError('') }} style={{ width: 110 }} /></label></div>
          </fieldset>
          <fieldset className="ps-section"><legend>Print</legend>
            <div className="ps-row">
              <label><input type="checkbox" checked={!!d.gridlines} onChange={(e) => patch({ gridlines: e.target.checked || undefined })} /> Gridlines</label>
              <label><input type="checkbox" checked={!!d.blackAndWhite} onChange={(e) => patch({ blackAndWhite: e.target.checked || undefined })} /> Black and white</label>
              <label><input type="checkbox" checked={!!d.headings} onChange={(e) => patch({ headings: e.target.checked || undefined })} /> Row and column headings</label>
            </div>
            <div className="ps-row"><label>Comments and notes: <select value={d.comments ?? ''} onChange={(e) => patch({ comments: (e.target.value || undefined) as PrintSettings['comments'] })}><option value="">(None)</option><option value="atEnd">At end of sheet</option><option value="asDisplayed">As displayed on sheet (notes only)</option></select></label></div>
          </fieldset>
          <fieldset className="ps-section"><legend>Page order</legend>
            <div className="ps-row">
              <label><input type="radio" name="ps-order" checked={d.pageOrder !== 'overThenDown'} onChange={() => patch({ pageOrder: undefined })} /> Down, then over</label>
              <label><input type="radio" name="ps-order" checked={d.pageOrder === 'overThenDown'} onChange={() => patch({ pageOrder: 'overThenDown' })} /> Over, then down</label>
            </div>
          </fieldset>
        </div>
      )}
      {error && <div className="ps-hint" role="alert" style={{ color: 'var(--danger)', marginTop: 6 }}>{error}</div>}
    </Modal>
  )
}
