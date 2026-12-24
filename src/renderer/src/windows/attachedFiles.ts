/** File commands of an attached window: files/useFileCommands.ts runs only where the document is. */
import type { AppCommand } from '../../../shared/appCommands'
import { isOpenable } from '../../../shared/fileTypes'
import { isQuitPending } from '../lifecycle/quitGate'
import { exportPdf } from '../print/printJob'
import { useUi } from '../state/ui'
import { pass, passFile } from './windows'

export function installAttachedFiles(commit: () => Promise<boolean>): () => void {
  const api = window.api?.app
  if (!api) return () => {}
  const report = (e: unknown) => { console.error('Mythra Ledger file operation:', e); void api.showError(e instanceof Error ? e.message : String(e)).catch(() => {}) }
  const run = async (id: AppCommand): Promise<void> => {
    if (id === 'file.new') return api.newWindow()
    if (passFile(id) || !await commit()) return
    if (id === 'file.close') api.close()
    else if (id === 'file.print') useUi.getState().set({ backstage: 'print', menu: null })
    else if (id === 'file.exportPdf') await exportPdf({ what: 'active' })
  }
  const command = (id: unknown) => { if (typeof id === 'string' && id.startsWith('file.') && !isQuitPending()) void run(id as AppCommand).catch(report) }
  const open = (path: unknown) => { if (typeof path === 'string' && path) pass('@open', path, { front: true, here: false }) }
  const custom = (e: Event) => command((e as CustomEvent<unknown>).detail), openPath = (e: Event) => open((e as CustomEvent<unknown>).detail)
  const drag = (e: DragEvent) => { if (e.dataTransfer?.types.includes('Files')) e.preventDefault() }
  const drop = (e: DragEvent) => {
    if (!e.dataTransfer?.files.length) return
    e.preventDefault(); e.stopPropagation()
    for (const file of Array.from(e.dataTransfer.files)) { const path = window.api.files.pathForFile(file); if (isOpenable(path)) open(path) }
  }
  const off = api.onCommand(command), offOpen = api.onOpenFile(open)
  window.addEventListener('cellar:command', custom)
  window.addEventListener('cellar:open-path', openPath)
  window.addEventListener('dragover', drag, true)
  window.addEventListener('drop', drop, true)
  return () => {
    off(); offOpen()
    window.removeEventListener('cellar:command', custom); window.removeEventListener('cellar:open-path', openPath)
    window.removeEventListener('dragover', drag, true); window.removeEventListener('drop', drop, true)
  }
}
