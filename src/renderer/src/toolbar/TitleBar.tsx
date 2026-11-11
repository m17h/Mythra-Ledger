/**
 * Title bar (matches Quill): Quick Access Toolbar, document name, Claude toggle.
 * Sits above the ribbon's tab row in the app's accent colour.
 */
import { FilePlus, FolderOpen, Redo2, Save, Undo2 } from 'lucide-react'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { run } from '../commands/registry'
import { focusGrid } from '../grid/controller'
import { ClaudeLogo } from '../claude/ClaudeLogo'

const isMac = typeof navigator !== 'undefined' && /Mac/i.test(navigator.platform)
const mod = isMac ? '⌘' : 'Ctrl+'
const fileCmd = (id: string) => window.dispatchEvent(new CustomEvent('cellar:command', { detail: id }))

export function documentName(filePath: string | null): string {
  return filePath ? filePath.split(/[\/]/).at(-1) ?? filePath : 'Book1'
}

export function TitleBar(): React.JSX.Element {
  const wb = useDoc((s) => s.workbook)
  const filePath = useDoc((s) => s.filePath)
  const dirty = useDoc((s) => s.dirty)
  useDoc((s) => s.version)
  const showClaude = useUi((s) => s.showClaude)
  const name = documentName(filePath)
  return (
    <header className={`titlebar ${isMac ? 'mac' : ''}`}>
      <div className="qat" role="toolbar" aria-label="Quick Access Toolbar">
        <button className="icon-btn" title={`New (${mod}N)`} aria-label="New" onMouseDown={(e) => e.preventDefault()} onClick={() => fileCmd('file.new')}><FilePlus size={15} strokeWidth={1.75} /></button>
        <button className="icon-btn" title={`Open (${mod}O)`} aria-label="Open" onMouseDown={(e) => e.preventDefault()} onClick={() => fileCmd('file.open')}><FolderOpen size={15} strokeWidth={1.75} /></button>
        <button className="icon-btn" title={`Save (${mod}S)`} aria-label="Save" onMouseDown={(e) => e.preventDefault()} onClick={() => fileCmd('file.save')}><Save size={15} strokeWidth={1.75} /></button>
        <button className="icon-btn" disabled={!wb.canUndo} title={wb.canUndo ? `Undo ${wb.undoLabel ?? ''} (${mod}Z)` : "Can't Undo"} aria-label="Undo" onMouseDown={(e) => e.preventDefault()} onClick={() => { run('edit.undo'); focusGrid() }}><Undo2 size={15} strokeWidth={1.75} /></button>
        <button className="icon-btn" disabled={!wb.canRedo} title={wb.canRedo ? `Redo ${wb.redoLabel ?? ''} (${mod}Y)` : "Can't Redo"} aria-label="Redo" onMouseDown={(e) => e.preventDefault()} onClick={() => { run('edit.redo'); focusGrid() }}><Redo2 size={15} strokeWidth={1.75} /></button>
      </div>
      <div className="titlebar-name" title={filePath ?? name}>
        {name}{dirty ? ' •' : ''}<span className="titlebar-app"> — Cellar</span>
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
