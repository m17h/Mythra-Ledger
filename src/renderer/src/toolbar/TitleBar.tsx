/**
 * Title bar (matches Quill): customizable Quick Access Toolbar, document name, Claude toggle.
 * Sits above the ribbon's tab row in the app's accent colour.
 */
import { useShallow } from 'zustand/react/shallow'
import { useRef, type ComponentType } from 'react'
import { ArrowDownAZ, ArrowDownZA, ChevronDown, FileDown, FilePlus, Filter, FolderOpen, Printer, Redo2, Save, Search, SpellCheck2, Undo2 } from 'lucide-react'
import { useDoc } from '../state/doc'
import { useUi, type MenuItem } from '../state/ui'
import { DEFAULT_QAT, useSettings } from '../state/settings'
import { isEnabled, run } from '../commands/registry'
import { focusGrid } from '../grid/controller'
import { openMenu } from '../menus/menus'
import { ClaudeLogo } from '../claude/ClaudeLogo'
import { isReadOnly } from '../files/readOnly'
import { useViews } from '../windows/state'
import { untitledName } from '../recovery/autorecover'

const isMac = typeof navigator !== 'undefined' && /Mac/i.test(navigator.platform)
const mod = isMac ? '⌘' : 'Ctrl+'
const fileCmd = (id: string) => window.dispatchEvent(new CustomEvent('cellar:command', { detail: id }))

type Icon = ComponentType<{ size?: number; strokeWidth?: number }>
/** Commands offered in Customize Quick Access Toolbar (Excel's list), in toolbar order. */
export const QAT_ITEMS: Record<string, { label: string; icon: Icon; shortcut?: string }> = {
  'file.new': { label: 'New', icon: FilePlus, shortcut: 'N' },
  'file.open': { label: 'Open', icon: FolderOpen, shortcut: 'O' },
  'file.save': { label: 'Save', icon: Save, shortcut: 'S' },
  'file.print': { label: 'Print Preview and Print', icon: Printer, shortcut: 'P' },
  'file.exportPdf': { label: 'Export to PDF', icon: FileDown },
  'review.spelling': { label: 'Spelling', icon: SpellCheck2 },
  'edit.undo': { label: 'Undo', icon: Undo2, shortcut: 'Z' },
  'edit.redo': { label: 'Redo', icon: Redo2, shortcut: 'Y' },
  'data.sortAsc': { label: 'Sort Ascending', icon: ArrowDownAZ },
  'data.sortDesc': { label: 'Sort Descending', icon: ArrowDownZA },
  'data.filter': { label: 'Filter', icon: Filter },
  'edit.find': { label: 'Find', icon: Search, shortcut: 'F' }
}
const ORDER = Object.keys(QAT_ITEMS)

export function documentName(filePath: string | null): string {
  return filePath ? filePath.split(/[\\/]/).at(-1) ?? filePath : 'Book1'
}

export function runQat(id: string): void {
  if (id.startsWith('file.')) fileCmd(id)
  else { run(id); if (!useUi.getState().dialog) focusGrid() }
}

/** Toggle a command in the QAT (kept in Excel's order). */
export function toggleQat(id: string, qat = useSettings.getState().qat): string[] {
  return qat.includes(id) ? qat.filter((x) => x !== id) : [...qat, id].sort((a, b) => ORDER.indexOf(a) - ORDER.indexOf(b))
}

function customizeMenu(): MenuItem[] {
  const qat = useSettings.getState().qat
  const collapsed = useUi.getState().ribbonCollapsed
  return [
    { label: 'Customize Quick Access Toolbar', disabled: true },
    ...ORDER.map((id) => ({ label: QAT_ITEMS[id].label, checked: qat.includes(id), action: () => useSettings.getState().update({ qat: toggleQat(id) }) })),
    { separator: true },
    { label: 'Reset to Default', action: () => useSettings.getState().update({ qat: [...DEFAULT_QAT] }) },
    { label: collapsed ? 'Show the Ribbon' : 'Collapse the Ribbon', action: () => useUi.getState().set({ ribbonCollapsed: !collapsed }) }
  ]
}

export function TitleBar(): React.JSX.Element {
  const wb = useDoc((s) => s.workbook)
  const filePath = useDoc((s) => s.filePath)
  const dirty = useDoc((s) => s.dirty)
  const qat = useSettings((s) => s.qat)
  useDoc(useShallow((s) => [s.workbook.canUndo, s.workbook.canRedo, s.workbook.undoLabel, s.workbook.redoLabel, ...qat.map(id => id.startsWith('file.') || isEnabled(id))]))
  useUi(useShallow(() => qat.map(id => id.startsWith('file.') || isEnabled(id))))
  const showClaude = useUi((s) => s.showClaude)
  const more = useRef<HTMLButtonElement>(null)
  useDoc((s) => s.version)
  const { index, count, doc } = useViews()
  const name = `${filePath ? documentName(filePath) : doc?.title ?? untitledName(wb) ?? 'Book1'}${count > 1 ? `:${index}` : ''}${doc?.readOnly || isReadOnly(wb) ? '  [Read-Only]' : ''}`
  return (
    <header className={`titlebar ${isMac ? 'mac' : ''}`}>
      <div className="qat" role="toolbar" aria-label="Quick Access Toolbar">
        {qat.filter((id) => QAT_ITEMS[id]).map((id) => {
          const it = QAT_ITEMS[id]
          const enabled = id === 'edit.undo' ? wb.canUndo : id === 'edit.redo' ? wb.canRedo : id.startsWith('file.') || isEnabled(id)
          const label = id === 'edit.undo' ? (enabled ? `Undo ${wb.undoLabel ?? ''}`.trim() : "Can't Undo") : id === 'edit.redo' ? (enabled ? `Redo ${wb.redoLabel ?? ''}`.trim() : "Can't Redo") : it.label
          const tip = it.shortcut && enabled ? `${label} (${mod}${it.shortcut})` : id === 'review.spelling' ? `${label} (F7)` : label
          return (
            <button key={id} type="button" className="icon-btn" aria-label={it.label} title={tip} disabled={!enabled} onMouseDown={(e) => e.preventDefault()} onClick={() => runQat(id)}>
              <it.icon size={15} strokeWidth={1.75} />
            </button>
          )
        })}
        <button
          ref={more}
          type="button"
          className="icon-btn qat-more"
          aria-label="Customize Quick Access Toolbar"
          aria-haspopup="menu"
          title="Customize Quick Access Toolbar"
          onMouseDown={(e) => e.preventDefault()}
          onClick={() => { const r = more.current!.getBoundingClientRect(); openMenu(r.left, r.bottom + 2, customizeMenu(), more.current!) }}
        >
          <ChevronDown size={12} />
        </button>
      </div>
      <div className="titlebar-name" title={filePath ?? name}>
        {name}{dirty ? ' •' : ''}<span className="titlebar-app"> — Mythra Ledger</span>
      </div>
      <button
        className={`ribbon-claude-btn ${showClaude ? 'active' : ''}`}
        aria-pressed={showClaude}
        title={showClaude ? 'Hide Claude (your chat stays open)' : `Ask Claude (${mod}Shift+K)`}
        onClick={() => run(showClaude ? 'view.toggleClaude' : 'claude.focus')}
      >
        <ClaudeLogo size={15} />
        <span>Claude</span>
      </button>
    </header>
  )
}
