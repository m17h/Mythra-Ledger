/** Dialogs of cell styles and themes: New / Modify / Duplicate Cell Style, Merge Styles, Customize Colors and Fonts. */
import { useEffect, useState } from 'react'
import type { CellStyle, NamedStyle, StylePart } from '@core/model/types'
import { findCellStyle, isNormal, partKey, STYLE_PARTS } from '@core/model/cellStyles'
import { cssFamily, resolveColor, THEME_SLOTS, type ThemeColors, type ThemeSlot } from '@core/model/theme'
import { colorLabel, SLOT_LABELS } from '@core/model/themes'
import { cmd } from '../host/cmd'
import { ctx } from '../commands/actions'
import { useDoc } from '../state/doc'
import { ColorField, ColorPalette } from '../toolbar/ColorPalette'
import { styleCss } from '../toolbar/CellStylesButton'
import { FONTS } from '../toolbar/fonts'
import { saveColorSet, saveFontPair } from '../toolbar/customThemes'
import { askOpenWorkbooks, type OpenWorkbookStyles } from '../toolbar/shareStyles'
import { FormatCellsDialog } from './FormatCellsDialog'
import { closeDialog, Field, Modal } from './Modal'
import { run } from '../commands/registry'

const PART_LABELS: Record<StylePart, string> = { number: 'Number', alignment: 'Alignment', font: 'Font', border: 'Border', fill: 'Fill', protection: 'Protection' }

/** In words, what a style says about one kind of formatting. */
export function describePart(s: CellStyle, part: StylePart, normal: { name: string; size: number }): string {
  switch (part) {
    case 'number': return s.numberFormat ?? 'General'
    case 'alignment': {
      const a = s.alignment ?? {}
      return [`Horizontal ${a.horizontal ?? 'general'}, vertical ${a.vertical ?? 'bottom'}`, a.wrapText && 'wrap text', a.shrinkToFit && 'shrink to fit', a.indent && `indent ${a.indent}`, a.textRotation && `rotated ${a.textRotation}`].filter(Boolean).join(', ')
    }
    case 'font': {
      const f = s.font ?? {}
      return [`${f.name ?? (f.scheme === 'major' ? 'Headings font' : normal.name)} ${f.size ?? normal.size}`, f.bold && 'bold', f.italic && 'italic', f.underline && 'underline', f.strike && 'strikethrough', f.color && colorLabel(f.color)].filter(Boolean).join(', ')
    }
    case 'border': {
      const edges = (['left', 'right', 'top', 'bottom', 'diagonal'] as const).filter((k) => s.border?.[k])
      return edges.length ? `${edges.join(', ')} border`.replace(/^./, (c) => c.toUpperCase()) : 'No borders'
    }
    case 'fill': return s.fill?.gradient ? 'Gradient' : s.fill?.pattern && s.fill.pattern !== 'solid' ? 'Pattern' : s.fill?.color ? colorLabel(s.fill.color) : 'No shading'
    case 'protection': return [s.protection?.locked === false ? 'Unlocked' : 'Locked', s.protection?.hidden && 'hidden'].filter(Boolean).join(', ')
  }
}

const message = (e: unknown) => (e instanceof Error ? e.message : String(e))

/** `mode` new: starts from the active cell. */
export function CellStyleDialog({ mode, name: of }: { mode: 'new' | 'modify' | 'duplicate'; name?: string }): React.JSX.Element {
  const { wb, sheet, sel } = ctx()
  const [start] = useState<{ was?: NamedStyle; name: string; style: CellStyle; parts: StylePart[] }>(() => {
    const free = (base: string) => { let i = 1; while (findCellStyle(wb.props, `${base} ${i}`)) i++; return `${base} ${i}` }
    const was = mode === 'new' ? undefined : findCellStyle(wb.props, of ?? '')
    if (was) return { was, name: mode === 'duplicate' ? free(was.name) : was.name, style: was.style, parts: [...was.parts] }
    const { named: _n, rich: _r, native: _x, ...style } = wb.styles.get(sheet.styleIdAt(sel.active.row, sel.active.col)) as CellStyle
    return { name: free('Style'), style, parts: [...STYLE_PARTS] }
  })
  const [name, setName] = useState(start.name)
  const [style, setStyle] = useState(start.style)
  const [parts, setParts] = useState(start.parts)
  const [formatting, setFormatting] = useState(false)
  const [error, setError] = useState('')
  const builtin = mode === 'modify' && start.was?.builtinId !== undefined
  const normal = mode === 'modify' && !!start.was && isNormal(start.was)

  if (formatting) return <FormatCellsDialog key="format" tab={normal ? 'font' : 'number'} base={normal ? { ...style, font: { ...wb.props.defaultFont, ...style.font } } : style} onApply={setStyleFrom} onCancel={() => { setFormatting(false); return false }} />
  function setStyleFrom(next: CellStyle): false {
    // What was formatted is included, as if its box had been ticked.
    const changed = STYLE_PARTS.filter((p) => partKey(next, p, wb.props) !== partKey(style, p, wb.props))
    setParts((x) => STYLE_PARTS.filter((p) => x.includes(p) || changed.includes(p)))
    setStyle(next)
    setFormatting(false)
    return false
  }
  const ok = (): boolean => {
    try {
      if (mode === 'modify') cmd.modifyCellStyle(wb, start.was!.name, { ...(builtin ? {} : { name }), style, parts })
      else cmd.createCellStyle(wb, { name, style, parts })
      return true
    } catch (e) { setError(message(e)); return false }
  }
  const title = mode === 'new' ? 'New Cell Style' : mode === 'duplicate' ? 'Duplicate Cell Style' : 'Modify Cell Style'
  return (
    <Modal key="style" title={title} width={440} onOk={ok} footer={<button className="btn left" onClick={() => setFormatting(true)}>Format…</button>}>
      <Field label="Style name:"><input value={name} disabled={builtin} maxLength={255} onChange={(e) => { setName(e.target.value); setError('') }} /></Field>
      {error && <div className="error-text" role="alert">{error}</div>}
      <fieldset className="box">
        <legend>{mode === 'new' ? 'Style includes (by example)' : 'Style includes'}</legend>
        {STYLE_PARTS.map((p) => (
          <label key={p} className="check block">
            <input type="checkbox" checked={parts.includes(p)} disabled={normal} onChange={(e) => setParts((x) => STYLE_PARTS.filter((q) => (q === p ? e.target.checked : x.includes(q))))} />
            <span className="cs-part">{PART_LABELS[p]}</span>
            <span className="muted">{describePart(style, p, wb.props.defaultFont)}</span>
          </label>
        ))}
      </fieldset>
      <div className="cs-sample"><span style={styleCss({ name, parts, style: Object.fromEntries(parts.map((p) => [KEY[p], style[KEY[p]]])) as CellStyle }, wb.theme)}>AaBbCc 123</span></div>
      {normal && <p className="muted small">Normal is the look of every cell without other formatting. Changing its font also changes the size of rows and columns that count in characters.</p>}
    </Modal>
  )
}
const KEY = { number: 'numberFormat', alignment: 'alignment', font: 'font', border: 'border', fill: 'fill', protection: 'protection' } as const

/** Take over styles from a workbook open in another window, or from a file. */
export function MergeStylesDialog(): React.JSX.Element {
  const { wb } = ctx()
  const [books, setBooks] = useState<OpenWorkbookStyles[]>([])
  const [at, setAt] = useState(0)
  const [replace, setReplace] = useState(false)
  const [error, setError] = useState('')
  useEffect(() => { let on = true; void askOpenWorkbooks().then((b) => { if (on) setBooks((x) => [...x, ...b]) }); return () => { on = false } }, [])
  const load = async (file: File | undefined) => {
    if (!file) return
    setError('')
    try {
      const { readCellStyles } = await import('@core/io/readCellStyles')
      const styles = await readCellStyles(await file.arrayBuffer())
      setBooks((x) => { setAt(x.length); return [...x, { name: file.name, styles }] })
    } catch (e) { setError(message(e)) }
  }
  const from = books[at]
  // Built-in styles nobody changed are the same everywhere.
  const useful = (from?.styles ?? []).filter((s) => !isNormal(s) && (s.builtinId === undefined || s.custom))
  const clash = useful.filter((s) => wb.props.cellStyles?.some((x) => x.name.toLowerCase() === s.name.toLowerCase()))
  return (
    <Modal title="Merge Styles" width={420} okLabel="Merge" onOk={() => {
      if (!from) { setError('Choose a workbook first'); return false }
      try { cmd.mergeCellStyles(wb, { cellStyles: from.styles }, replace) } catch (e) { setError(message(e)); return false }
    }}>
      <div className="field-label">Merge styles from:</div>
      <div className="list-box" style={{ height: 120 }} role="listbox" aria-label="Workbooks">
        {books.map((b, i) => <div key={i} role="option" aria-selected={i === at} className={`list-item ${i === at ? 'active' : ''}`} onClick={() => setAt(i)}>{b.name}</div>)}
        {!books.length && <div className="list-item muted">No other workbook is open. Choose a file instead.</div>}
      </div>
      <label className="btn cs-file">Choose a file…<input type="file" accept=".xlsx,.xlsm,.xltx" onChange={(e) => { void load(e.target.files?.[0]); e.target.value = '' }} /></label>
      {from && <div className="muted small">{useful.length ? `${useful.length} style${useful.length === 1 ? '' : 's'}: ${useful.slice(0, 6).map((s) => s.name).join(', ')}${useful.length > 6 ? ' …' : ''}` : 'This workbook has no styles of its own.'}</div>}
      <label className="check"><input type="checkbox" checked={replace} disabled={!clash.length} onChange={(e) => setReplace(e.target.checked)} /> Replace styles that have the same name{clash.length ? ` (${clash.length})` : ''}</label>
      {error && <div className="error-text" role="alert">{error}</div>}
    </Modal>
  )
}

export function TabColorDialog({ sheetId }: { sheetId: string }): React.JSX.Element {
  const color = ctx().wb.getSheet(sheetId)?.props.tabColor
  return (
    <Modal title="Tab Color" width={256}>
      <ColorPalette value={color} noneLabel="No Color" onPick={(c) => { run('sheet.tabColor', { sheetId, color: c }); closeDialog() }} />
    </Modal>
  )
}

export function ThemeColorsDialog(): React.JSX.Element {
  const theme = useDoc((s) => s.workbook.theme)
  const [colors, setColors] = useState<ThemeColors>(theme.colors)
  const [name, setName] = useState('Custom 1')
  const order: ThemeSlot[] = ['dk1', 'lt1', 'dk2', 'lt2', ...THEME_SLOTS.slice(4)]
  return (
    <Modal title="Create New Theme Colors" width={620} okLabel="Save" onOk={() => {
      const label = name.trim()
      if (!label) return false
      saveColorSet({ name: label, colors })
      cmd.setThemeColors(ctx().wb, label, colors)
    }} footer={<button className="btn left" onClick={() => setColors(theme.colors)}>Reset</button>}>
      <div className="grid2 th-colors">
        {order.map((slot) => (
          <div key={slot} className="field inline"><span className="field-label">{SLOT_LABELS[slot]}</span><ColorField label={SLOT_LABELS[slot]} value={colors[slot]} onChange={(c) => c && setColors((x) => ({ ...x, [slot]: resolveColor(c, theme.colors) }))} /></div>
        ))}
      </div>
      <div className="th-sample" aria-hidden="true">
        {([['lt1', 'dk1'], ['dk1', 'lt1'], ['lt2', 'dk2'], ['dk2', 'lt2']] as const).map(([bg, ink]) => (
          <span key={bg} style={{ background: colors[bg], color: colors[ink] }}>Text <u style={{ color: colors.hlink }}>Link</u> <i>{THEME_SLOTS.slice(4, 10).map((s) => <b key={s} style={{ background: colors[s] }} />)}</i></span>
        ))}
      </div>
      <Field label="Name:"><input value={name} maxLength={80} onChange={(e) => setName(e.target.value)} /></Field>
    </Modal>
  )
}

export function ThemeFontsDialog(): React.JSX.Element {
  const theme = useDoc((s) => s.workbook.theme)
  const [major, setMajor] = useState(theme.major), [minor, setMinor] = useState(theme.minor), [name, setName] = useState('Custom 1')
  return (
    <Modal title="Create New Theme Fonts" width={420} okLabel="Save" onOk={() => {
      const f = { name: name.trim(), major: major.trim(), minor: minor.trim() }
      if (!f.name || !f.major || !f.minor) return false
      saveFontPair(f)
      cmd.setThemeFonts(ctx().wb, f.name, f.major, f.minor)
    }}>
      <Field label="Heading font:"><input list="th-fonts" value={major} onChange={(e) => setMajor(e.target.value)} /></Field>
      <Field label="Body font:"><input list="th-fonts" value={minor} onChange={(e) => setMinor(e.target.value)} /></Field>
      <datalist id="th-fonts">{FONTS.map((f) => <option key={f} value={f} />)}</datalist>
      <fieldset className="box"><legend>Sample</legend><div style={{ fontFamily: cssFamily(major), fontSize: 20 }}>Heading</div><div style={{ fontFamily: cssFamily(minor) }}>Body text body text body text.</div></fieldset>
      <Field label="Name:"><input value={name} maxLength={80} onChange={(e) => setName(e.target.value)} /></Field>
    </Modal>
  )
}
