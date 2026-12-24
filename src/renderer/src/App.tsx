/**
 * Application layout: ribbon, formula bar, grid + sheet tabs, Claude dock, status bar.
 */
import { lazy, Suspense, useEffect, useRef, useState } from 'react'
import { useFileCommands } from '@renderer/files/useFileCommands'
import { APP_COMMANDS, type AppCommand } from '../../shared/appCommands'
import { Ribbon } from './toolbar/Ribbon'
import { TitleBar } from './toolbar/TitleBar'
import { Backstage } from './backstage/Backstage'
import { MOTION, motionState, usePresence } from './motion/presence'
import { FormulaBar } from './toolbar/FormulaBar'
import { GridPanes } from './grid/GridPanes'
import { SheetTabs } from './sheets/SheetTabs'
import { StatusBar } from './statusbar/StatusBar'
import { FileNotice } from './files/FileNotice'
import { ContextMenu } from './menus/ContextMenu'
import { FilterMenu } from './filter/FilterMenu'
import { PivotMenu } from './analysis/PivotMenu'
import { Dialogs } from './dialogs/Dialogs'
import { useUi } from './state/ui'
import { registerActions } from './commands/actions'
import { registerCommentActions } from './comments/actions'
import { CommentsPane } from './comments/CommentsPane'
import { registerSlicerActions } from './slicers/slicerActions'
import { registerObjectActions } from './objects/objectActions'
import { installObjectSelectionTracking } from './objects/state'
import { registerFeatureActions } from './commands/featureActions'
import { registerAnalysisActions } from './analysis/analysisActions'
import { registerTableActions } from './tables/tableActions'
import { registerAuditActions } from './audit/auditActions'
import { registerWhatIfActions } from './whatif/whatifActions'
import { QuickAnalysisPanel } from './whatif/QuickAnalysis'
import { registerDataActions } from './data/dataActions'
import { registerAutomateActions } from './automate/automateActions'
import { RecorderBar } from './automate/AutomateTab'
import { installLinks } from './data/links'
import { installOnline } from './data/online'
import { installQueries } from './data/queries'
import { isAttached } from './windows/attached'
import { installAttachedFiles } from './windows/attachedFiles'
import { registerWindowActions } from './windows/windowActions'
import { installWindows } from './windows/windows'
import { QueriesPane } from './data/QueriesPane'
import { GetDataWindow } from './data/GetDataWindow'
import { installAuditTracking } from './audit/state'
import { WatchWindow } from './audit/WatchWindow'
import { ChartFormatPane } from './charts/FormatPane'
import { ObjectPane } from './objects/ShapePane'
import { PivotFieldsPane } from './analysis/PivotPane'
import { RecoveryPane } from './recovery/RecoveryPane'
import { getCommand, run, setErrorReporter } from './commands/registry'
import { handleShortcut } from './commands/keyboard'
import { commitEdit } from './editing/session'
import { answerStyleRequests } from './toolbar/shareStyles'
import { undoEdit } from './editing/richEdit'
import { installFlashTracking } from './state/flash'
import { focusGrid } from './grid/controller'
import { installQuitGate } from './lifecycle/quitGate'
import { useClosingSurface } from './motion/surface'
import { installPasswordHash, showRefusals } from './protection/actions'
import { registerProtectionActions } from './protection/protectionActions'
const ClaudePanel = lazy(() => import('./claude/ClaudePanel').then(m => ({ default: m.ClaudePanel })))

registerActions()
registerObjectActions()
registerSlicerActions()
registerCommentActions()
installObjectSelectionTracking()
registerFeatureActions()
registerAnalysisActions()
registerTableActions()
registerAuditActions()
registerWhatIfActions()
registerDataActions()
registerAutomateActions()
registerWindowActions()
registerProtectionActions()
installPasswordHash()
showRefusals()
installAuditTracking()
// Data from outside belongs to the document: its first window reads it.
if (!isAttached()) installLinks()
installOnline()
if (!isAttached()) installQueries()
installFlashTracking()
answerStyleRequests()
installWindows()
setErrorReporter((_id, message) => void useUi.getState().showMessage('Mythra Ledger', message))

/** Commit any in-progress cell / formula-bar edit (used before save/close). */
async function commitPendingEdit(): Promise<boolean> {
  if (!useUi.getState().editing) return true
  return commitEdit(null)
}

function AttachedFileCommands(): null {
  useEffect(() => installAttachedFiles(commitPendingEdit), [])
  return null
}

function FileCommands(): null {
  useFileCommands({ beforeFileAction: commitPendingEdit })
  return null
}

const TEXT_EDIT_CMDS: Partial<Record<AppCommand, string>> = {
  'edit.copy': 'copy',
  'edit.cut': 'cut',
  'edit.paste': 'paste',
  'edit.undo': 'undo',
  'edit.redo': 'redo',
  'edit.selectAll': 'selectAll',
  'edit.delete': 'delete'
}

function isTextField(el: Element | null): el is HTMLInputElement | HTMLTextAreaElement {
  if (!el) return false
  if (el.classList.contains('grid-focus-sink')) return false
  if (el instanceof HTMLTextAreaElement) return true
  if (el instanceof HTMLInputElement) return !['checkbox', 'radio', 'button', 'range', 'color'].includes(el.type)
  return (el as HTMLElement).isContentEditable
}

/** Route a native-menu / custom-event command. File commands are handled by useFileCommands. */
export function handleAppCommand(id: string): void {
  if (id.startsWith('file.')) return
  const active = document.activeElement
  const native = TEXT_EDIT_CMDS[id as AppCommand]
  if (native && isTextField(active)) {
    // Formatted text in the cell editor keeps its own undo list.
    if (useUi.getState().editing?.runs && active!.matches('[data-editor]') && (native === 'undo' || native === 'redo')) return void undoEdit(native === 'undo' ? -1 : 1)
    // Text inputs (cell editor, formula bar, dialogs, Claude panel) get native editing behaviour.
    try {
      if (native === 'paste') {
        if (!document.execCommand('paste')) {
          void navigator.clipboard.readText().then((t) => document.execCommand('insertText', false, t))
        }
      } else document.execCommand(native)
    } catch {
      /* ignore */
    }
    return
  }
  if (getCommand(id)) run(id)
}

/**
 * Mounted the first time the user opens Claude, then kept mounted while hidden so closing the panel
 * never drops the chat, a reply that is still streaming, or tool calls in flight.
 */
function ClaudeDock({ open }: { open: boolean }): React.JSX.Element {
  const width = useUi((s) => s.claudeWidth)
  const drag = useRef<{ x: number; w: number } | null>(null)
  // Slides in from the right; stays visible while it slides out, then hides (still mounted).
  const { mounted, closing } = usePresence(open, MOTION.base)
  const surface = useClosingSurface<HTMLElement>(open, closing, focusGrid)
  return (
    <>
      <div
        hidden={!mounted}
        className="dock-resizer"
        role="separator"
        aria-orientation="vertical"
        aria-label="Resize Claude panel"
        title="Drag to resize · double-click to collapse"
        onPointerDown={(e) => {
          drag.current = { x: e.clientX, w: width }
          ;(e.target as HTMLElement).setPointerCapture(e.pointerId)
        }}
        onPointerMove={(e) => {
          const d = drag.current
          if (!d) return
          const w = Math.max(260, Math.min(window.innerWidth * 0.7, d.w + d.x - e.clientX))
          useUi.getState().set({ claudeWidth: Math.round(w) })
        }}
        onPointerUp={() => {
          drag.current = null
          localStorage.setItem('cellar.claudeWidth', String(useUi.getState().claudeWidth))
        }}
        onDoubleClick={() => useUi.getState().set({ showClaude: false })}
      />
      <aside {...surface} className="claude-dock" hidden={!mounted} data-motion="slide-right" data-state={motionState(closing)} style={{ width, ...(mounted ? {} : { display: 'none' }) }} aria-label="Claude">
        <Suspense fallback={<div role="status" className="panel-loading">Loading Claude…</div>}><ClaudePanel /></Suspense>
      </aside>
    </>
  )
}

export function App(): React.JSX.Element {
  useEffect(() => installQuitGate(() => {
    const ui = useUi.getState()
    return !!ui.editing && ui.dialog?.type === 'message'
  }), [])
  const showClaude = useUi((s) => s.showClaude)
  const showFormulaBar = useUi((s) => s.showFormulaBar)
  const [claudeMounted, setClaudeMounted] = useState(showClaude)
  // Launch animation: chrome drops in and the sheet rises into place once, when the window opens.
  const [intro, setIntro] = useState(true)
  useEffect(() => { const t = setTimeout(() => setIntro(false), 1200); return () => clearTimeout(t) }, [])
  useEffect(() => { if (showClaude) setClaudeMounted(true) }, [showClaude])

  // restore persisted layout prefs
  useEffect(() => {
    const w = Number(localStorage.getItem('cellar.claudeWidth'))
    // The Claude panel always starts closed; it opens when the user asks for Claude.
    if (w > 0) useUi.getState().set({ claudeWidth: w })
  }, [])

  // native menu commands
  useEffect(() => {
    const api = (window as unknown as { api?: { app?: { onCommand?: (cb: (c: AppCommand) => void) => () => void } } }).api
    const off = api?.app?.onCommand?.((c) => handleAppCommand(c))
    const custom = (e: Event) => {
      const id = (e as CustomEvent<string>).detail
      if (typeof id === 'string' && (APP_COMMANDS as readonly string[]).includes(id)) handleAppCommand(id)
    }
    window.addEventListener('cellar:command', custom)
    return () => {
      off?.()
      window.removeEventListener('cellar:command', custom)
    }
  }, [])

  // shortcuts when focus is on non-text chrome (ribbon buttons, tabs, ...)
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      const t = e.target as Element | null
      if (t && (t.classList?.contains('grid-focus-sink') || isTextField(t) || t instanceof HTMLSelectElement)) return
      if (t?.closest?.('.modal, .menu, .filter-menu, .claude-dock, .backstage')) return
      if (useUi.getState().backstage) return
      if (handleShortcut(e, false)) return
      if (e.key === 'Escape') focusGrid()
    }
    window.addEventListener('keydown', onKey)
    return () => window.removeEventListener('keydown', onKey)
  }, [])

  return (
    <div className={`app ${intro ? 'app-intro' : ''}`}>
      {isAttached() ? <AttachedFileCommands /> : <FileCommands />}
      <TitleBar />
      <Ribbon />
      {showFormulaBar && <FormulaBar />}
      <RecorderBar />
      <FileNotice />
      <div className="main">
        {!isAttached() && <RecoveryPane />}
        <div className="workspace">
          <GridPanes />
          <SheetTabs />
          <WatchWindow />
        </div>
        <ChartFormatPane />
        <ObjectPane />
        <CommentsPane />
        <QueriesPane />
        <PivotFieldsPane />
        {claudeMounted && <ClaudeDock open={showClaude} />}
      </div>
      <StatusBar />
      <ContextMenu />
      <FilterMenu />
      <PivotMenu />
      <QuickAnalysisPanel />
      <GetDataWindow />
      <Dialogs />
      <Backstage />
    </div>
  )
}
