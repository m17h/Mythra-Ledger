/**
 * File tab (backstage), matching Quill: Info, New, Open, Save, Save As, Export, Print, Close, Options.
 * Slides in over the workbook and animates out when closed (Escape, the back arrow, or an action).
 */
import { useEffect, useMemo, useState } from 'react'
import { countText } from '@core/format'
import { ArrowLeft, FileDown, FilePlus, FileSpreadsheet, FileText, FolderOpen, History, Info, Printer, Save, SaveAll, Settings, X } from 'lucide-react'
import { useDoc } from '../state/doc'
import { useDocValue } from '../host/useDocValue'
import { docQuery } from '../host/route'
import { hostFor } from '../host/current'
import { docStats } from '../host/docOps'
import { useUi, type BackstagePage } from '../state/ui'
import { useSettings } from '../state/settings'
import { FormulaOptions } from '../audit/FormulaOptions'
import { focusGrid } from '../grid/controller'
import { MOTION, motionState, usePresentValue } from '../motion/presence'
import { useClosingSurface } from '../motion/surface'
import { documentName } from '../toolbar/TitleBar'
import { TEMPLATES } from './templates'
import { PrintPage } from './PrintPage'
import { clampMinutes, type Theme } from '../state/settings'
import { ProtectCard } from './ProtectCard'
import { VersionHistory } from '../versions/VersionHistory'
import { VersionOptions } from '../versions/VersionOptions'
import { RegionOptions } from './RegionOptions'
import { isAttached } from '../windows/attached'
import { passBackstage } from '../windows/windows'
import './backstage.css'

const fileCmd = (id: string) => window.dispatchEvent(new CustomEvent('cellar:command', { detail: id }))
export const closeBackstage = (): void => {
  useUi.getState().set({ backstage: null })
  requestAnimationFrame(() => focusGrid())
}
/** Close the File tab, then run a file command (save dialogs etc. appear over the workbook). */
const file = (id: string) => { closeBackstage(); fileCmd(id) }

function InfoPage(): React.JSX.Element {
  const wb = useDoc((s) => s.workbook)
  const filePath = useDoc((s) => s.filePath)
  useDoc((s) => s.version)
  const [title, setTitle] = useState(wb.props.title ?? '')
  const [author, setAuthor] = useState(wb.props.author ?? '')
  const { value: stats } = useDocValue(() => (hostFor(wb) ? docQuery<ReturnType<typeof docStats>>('docStats') : docStats(wb)), [wb, useDoc.getState().version], { cells: 0, formulas: 0, comments: 0, hidden: 0 })
  const save = () => {
    if (title !== (wb.props.title ?? '') || author !== (wb.props.author ?? '')) wb.setWorkbookProps({ ...wb.props, title: title || undefined, author: author || undefined })
  }
  return (
    <div className="bs-page">
      <h1>Info</h1>
      <div className="bs-path">{filePath ?? 'This workbook has not been saved yet.'}</div>
      <div className="bs-info-grid">
        <div className="bs-cards">
          <ProtectCard />
          <section className="bs-card">
            <h3>Inspect Workbook</h3>
            <p>Before sharing, be aware that this workbook contains:</p>
            <ul>
              <li>{wb.sheets.length} sheet{wb.sheets.length === 1 ? '' : 's'}{stats.hidden ? ` (${stats.hidden} hidden)` : ''}</li>
              <li>{stats.comments} note{stats.comments === 1 ? '' : 's'}</li>
              <li>{wb.names.filter((n) => !n.hidden).length} defined name{wb.names.filter((n) => !n.hidden).length === 1 ? '' : 's'}</li>
              <li>Workbook properties and author name</li>
            </ul>
          </section>
          <section className="bs-card">
            <h3>Calculation</h3>
            <p>Formulas recalculate {wb.props.calcMode === 'manual' ? 'only when you press F9 (manual)' : wb.props.calcMode === 'autoNoTable' ? 'automatically, except for data tables (F9 calculates them)' : 'automatically'}.</p>
          </section>
        </div>
        <aside className="bs-props">
          <h3>Properties</h3>
          <dl>
            <dt>Sheets</dt><dd>{wb.sheets.length}</dd>
            <dt>Cells used</dt><dd>{countText(stats.cells)}</dd>
            <dt>Formulas</dt><dd>{countText(stats.formulas)}</dd>
            <dt>Title</dt><dd><input aria-label="Title" value={title} placeholder="Add a title" onChange={(e) => setTitle(e.target.value)} onBlur={save} /></dd>
            <dt>Author</dt><dd><input aria-label="Author" value={author} placeholder="Add an author" onChange={(e) => setAuthor(e.target.value)} onBlur={save} /></dd>
          </dl>
        </aside>
      </div>
    </div>
  )
}

/** A tiny sheet-shaped preview for template tiles. */
function TemplatePreview({ id }: { id: string }): React.JSX.Element {
  const rows: Record<string, string[]> = {
    blank: [],
    budget: ['T', '', 'H', 'r', 'r', 'r', 'r', 'r', 'S', 'S'],
    invoice: ['T', 'r', 'r', '', 'H', 'r', 'r', 'r', 'r', 'S'],
    todo: ['T', '', 'H', 'r', 'r', 'r', 'r', 'r', 'r', 'r']
  }
  return (
    <div className="tpl-page" aria-hidden="true">
      {(rows[id] ?? []).map((k, i) => <i key={i} className={`tpl-row tpl-${k || 'gap'}`} />)}
    </div>
  )
}

function NewPage(): React.JSX.Element {
  const use = async (id: string) => {
    const t = TEMPLATES.find((x) => x.id === id)
    if (!t) return
    const api = window.api?.app
    if (useDoc.getState().dirty) {
      if (api ? !(await api.confirmReplace()) : !window.confirm('Replace the current workbook? Unsaved changes will be lost.')) return
    }
    useDoc.getState().setWorkbook(t.build(), null)
    closeBackstage()
  }
  return (
    <div className="bs-page">
      <h1>New</h1>
      <div className="tpl-grid">
        <button type="button" className="tpl" onClick={() => file('file.new')}><TemplatePreview id="blank" /><span>Blank workbook</span></button>
        {TEMPLATES.map((t) => (
          <button type="button" key={t.id} className="tpl" title={t.description} onClick={() => void use(t.id)}>
            <TemplatePreview id={t.id} /><span>{t.name}</span><small>{t.description}</small>
          </button>
        ))}
      </div>
      <p className="muted small">A blank workbook opens in a new window. Templates replace the workbook in this window (you'll be asked to save changes first).</p>
    </div>
  )
}

function OpenPage(): React.JSX.Element {
  const [recent, setRecent] = useState<string[] | null>(null)
  useEffect(() => {
    const fn = window.api?.files?.recent
    if (!fn) { setRecent([]); return }
    void fn().then(setRecent).catch(() => setRecent([]))
  }, [])
  const openPath = (path: string) => { closeBackstage(); window.dispatchEvent(new CustomEvent('cellar:open-path', { detail: path })) }
  return (
    <div className="bs-page">
      <h1>Open</h1>
      <div className="row gap"><button type="button" className="bs-big" onClick={() => file('file.open')}><FolderOpen size={22} /><span>Browse…</span></button></div>
      <h3>Recent</h3>
      <div className="bs-recent" role="list">
        {recent === null ? <p className="muted">Loading…</p> : recent.length ? recent.map((p) => (
          <button type="button" role="listitem" key={p} className="bs-recent-item" onClick={() => openPath(p)}>
            {/\.(csv|tsv)$/i.test(p) ? <FileText size={18} /> : <FileSpreadsheet size={18} />}
            <span><strong>{documentName(p)}</strong><small>{p}</small></span>
          </button>
        )) : <p className="muted">You haven't opened any files recently.</p>}
      </div>
    </div>
  )
}

function ExportPage(): React.JSX.Element {
  const items: [string, string, string, typeof FileDown][] = [
    ['file.saveAs', 'Excel Workbook (.xlsx, .xlsm)', 'Save a copy that opens in Microsoft Excel and other spreadsheet apps.', FileSpreadsheet],
    ['file.exportCsv', 'CSV (comma delimited)', 'Save the current sheet as plain values, one row per line.', FileText],
    ['file.exportOds', 'OpenDocument Spreadsheet (.ods)', 'Save a copy for LibreOffice and other apps that use OpenDocument files.', FileSpreadsheet],
    ['file.exportPdf', 'PDF (.pdf)', 'Save the active sheet as a PDF with its page setup: margins, headers and footers, print titles and scaling.', FileDown]
  ]
  return (
    <div className="bs-page">
      <h1>Export</h1>
      <div className="bs-export">
        {items.map(([id, label, desc, I]) => (
          <button type="button" key={id} className="bs-export-item" onClick={() => file(id)}><I size={26} /><span><strong>{label}</strong><small>{desc}</small></span></button>
        ))}
      </div>
    </div>
  )
}

function Toggle(props: { label: string; hint: string; checked: boolean; onChange(v: boolean): void }): React.JSX.Element {
  return (
    <label className="bs-option">
      <input type="checkbox" checked={props.checked} onChange={(e) => props.onChange(e.target.checked)} />
      <span><strong>{props.label}</strong><small>{props.hint}</small></span>
    </label>
  )
}

function OptionsPage(): React.JSX.Element {
  const settings = useSettings()
  const showFormulaBar = useUi((s) => s.showFormulaBar)
  return (
    <div className="bs-page">
      <h1>Options</h1>
      <section className="bs-card bs-options">
        <h3>Display</h3>
        <Toggle label="Show cell gridlines" hint="Draw the light lines between cells. Turning this off hides them on every sheet; it doesn't change your files." checked={settings.showGridlines} onChange={(v) => settings.update({ showGridlines: v })} />
        <Toggle label="Show formula bar" hint="The bar above the grid that shows the active cell's contents." checked={showFormulaBar} onChange={(v) => useUi.getState().set({ showFormulaBar: v })} />
      </section>
      <section className="bs-card bs-options">
        <h3>Motion</h3>
        <Toggle label="Reduce animations" hint="Open and close menus, dialogs and panels instantly. Mythra Ledger also follows your system's reduced-motion setting." checked={settings.reduceMotion} onChange={(v) => settings.update({ reduceMotion: v })} />
      </section>
      <section className="bs-card bs-options">
        <h3>Personalize</h3>
        <label className="bs-option bs-option-row">
          <span><strong>User name</strong><small>The name your comments and notes are signed with, in this app and in the files you save. Left empty, it is “Author”.</small></span>
          <input type="text" aria-label="User name" placeholder="Author" maxLength={100} value={settings.userName} onChange={(e) => settings.update({ userName: e.target.value })} />
        </label>
        <label className="bs-option bs-option-row">
          <span><strong>Office Theme</strong><small>Dark mode darkens the ribbon, menus, dialogs and the sheet background. Cell colours you set are kept; automatic (black) text turns light.</small></span>
          <select aria-label="Office Theme" value={settings.theme} onChange={(e) => settings.update({ theme: e.target.value as Theme })}>
            <option value="system">Use system setting</option>
            <option value="light">Light</option>
            <option value="dark">Dark</option>
          </select>
        </label>
      </section>
      <RegionOptions />
      <section className="bs-card bs-options">
        <h3>Tables</h3>
        <Toggle label="Include new rows and columns in tables" hint="A table grows when you type or paste directly below or beside it. Undo takes the growth back and keeps what you typed." checked={settings.tableAutoExpand} onChange={(v) => settings.update({ tableAutoExpand: v })} />
        <Toggle label="Fill formulas in tables to create calculated columns" hint="A formula entered in one cell of a table column fills the whole column." checked={settings.tableAutoFill} onChange={(v) => settings.update({ tableAutoFill: v })} />
        <Toggle label="Use table names in formulas" hint="Pointing at table cells while writing a formula inserts names such as Table1[Sales] instead of B2:B20." checked={settings.tableNamesInFormulas} onChange={(v) => settings.update({ tableNamesInFormulas: v })} />
      </section>
      <FormulaOptions />
      <section className="bs-card bs-options">
        <h3>Editing</h3>
        <Toggle label="Show the Paste Options button when content is pasted" hint="Offers other ways to paste beside the pasted cells. Press Ctrl to open it." checked={settings.showPasteOptions} onChange={(v) => settings.update({ showPasteOptions: v })} />
        <Toggle label="Show the Quick Analysis button when cells are selected" hint="Formats, charts, totals, tables and sparklines for the selection. Ctrl+Q opens it at any time." checked={settings.showQuickAnalysis} onChange={(v) => settings.update({ showQuickAnalysis: v })} />
      </section>
      <section className="bs-card bs-options">
        <h3>Save</h3>
        <Toggle label="Save AutoRecover information" hint="While a workbook has unsaved changes, Mythra Ledger keeps a recovery copy in its own data folder (never over your file). After a crash you can reopen it from Document Recovery." checked={settings.autoRecover} onChange={(v) => settings.update({ autoRecover: v })} />
        <label className="bs-option bs-option-row">
          <span><strong>AutoRecover interval</strong><small>How often the recovery copy is updated.</small></span>
          <span className="bs-inline">every <input type="number" aria-label="AutoRecover minutes" min={1} max={120} value={settings.autoRecoverMinutes} disabled={!settings.autoRecover} onChange={(e) => settings.update({ autoRecoverMinutes: clampMinutes(e.target.value) })} /> minutes</span>
        </label>
      </section>
      <VersionOptions />
      <section className="bs-card bs-options">
        <h3>Advanced</h3>
        <Toggle label="Run document in background thread (experimental)" hint="Keeps the workbook, calculation and undo history in a background thread so typing and scrolling never wait for big operations. Takes effect in new windows. AutoRecover and some commands are not available yet in this mode." checked={settings.docHost} onChange={(v) => settings.update({ docHost: v })} />
      </section>
      <UpdatesSection />
    </div>
  )
}

function UpdatesSection(): React.JSX.Element {
  const [version, setVersion] = useState('')
  const [checking, setChecking] = useState(false)
  useEffect(() => { void window.api.app.version().then(setVersion, () => {}) }, [])
  const check = (): void => {
    setChecking(true)
    void window.api.app.checkForUpdates().catch(() => {}).finally(() => setChecking(false))
  }
  return (
    <section className="bs-card bs-options">
      <h3>Updates</h3>
      <div className="bs-option bs-option-row">
        <span><strong>Mythra Ledger{version ? ` ${version}` : ''}</strong><small>Mythra Ledger checks for updates when it starts and downloads them in the background, then asks before restarting. You can also update it from Mythra Work.</small></span>
        <button type="button" className="bs-update-check" disabled={checking} onClick={check}>{checking ? 'Checking…' : 'Check for Updates'}</button>
      </div>
    </section>
  )
}

const NAV: [BackstagePage | 'save' | 'saveAs' | 'close', string, typeof Info][] = [
  ['info', 'Info', Info], ['new', 'New', FilePlus], ['open', 'Open', FolderOpen], ['save', 'Save', Save], ['saveAs', 'Save As', SaveAll], ['history', 'Version History', History],
  ['export', 'Export', FileDown], ['print', 'Print', Printer], ['close', 'Close', X]
]

export function Backstage(): React.JSX.Element | null {
  const current = useUi((s) => s.backstage)
  const { value: page, closing } = usePresentValue(current, MOTION.base)
  const surface = useClosingSurface<HTMLDivElement>(!!current, closing, focusGrid)
  const filePath = useDoc((s) => s.filePath)
  useEffect(() => {
    if (!current) return
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape' && !useUi.getState().dialog) { e.preventDefault(); e.stopPropagation(); closeBackstage() }
    }
    window.addEventListener('keydown', onKey, true)
    requestAnimationFrame(() => (document.querySelector('.bs-nav button.active') as HTMLElement | null)?.focus({ preventScroll: true }))
    return () => window.removeEventListener('keydown', onKey, true)
  }, [current])
  if (!page) return null
  return (
    <div {...surface} className="backstage" data-state={motionState(closing)} role="dialog" aria-modal="true" aria-label={`File — ${documentName(filePath)}`}>
      <nav className="bs-nav">
        <button type="button" className="bs-back" aria-label="Back to workbook" title="Back (Esc)" onClick={closeBackstage}><ArrowLeft size={18} /></button>
        {NAV.map(([id, label, I]) => (
          <button
            type="button"
            key={id}
            className={page === id ? 'active' : ''}
            aria-current={page === id ? 'page' : undefined}
            onClick={() => {
              if (id === 'save') file('file.save')
              else if (id === 'saveAs') file('file.saveAs')
              else if (id === 'close') file('file.close')
              // What is about the document as a whole is shown by the window that has it.
              else if (isAttached() && (id === 'info' || id === 'open' || id === 'new' || id === 'history')) { closeBackstage(); passBackstage(id) }
              else useUi.getState().set({ backstage: id })
            }}
          >
            <I size={16} />{label}
          </button>
        ))}
        <span className="flex" />
        <button type="button" className={page === 'options' ? 'active' : ''} onClick={() => useUi.getState().set({ backstage: 'options' })}><Settings size={16} />Options</button>
      </nav>
      <main className="bs-main">
        <div className="bs-page-wrap" key={page}>
          {page === 'info' && <InfoPage />}
          {page === 'new' && <NewPage />}
          {page === 'open' && <OpenPage />}
          {page === 'history' && <VersionHistory />}
          {page === 'export' && <ExportPage />}
          {page === 'print' && <PrintPage />}
          {page === 'options' && <OptionsPage />}
        </div>
      </main>
    </div>
  )
}

