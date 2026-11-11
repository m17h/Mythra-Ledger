import { useEffect, useRef } from 'react'
import { Workbook } from '@core/model/workbook'
import { importXlsx, exportXlsx } from '@core/io/xlsx'
import { importCsv, exportCsv } from '@core/io/csv'
import { useDoc } from '@renderer/state/doc'
import { useUi } from '@renderer/state/ui'
import { recoveredName, recoverySuggestedPath } from '@renderer/recovery/autorecover'
import { exportPdf } from '@renderer/print/printJob'
import type { AppCommand } from '../../../shared/appCommands'

const filename = (path: string) => path.split(/[\\/]/).at(-1) ?? path
const workbookPath = (path: string | null) => path && /\.xlsx$/i.test(path) ? path : undefined

/** Mount ONCE in App. Also accepts cellar:command CustomEvents from ribbon buttons. */
export function useFileCommands(options: { beforeFileAction?: () => void | boolean | Promise<void | boolean> } = {}): void {
  const beforeAction = useRef(options.beforeFileAction)
  beforeAction.current = options.beforeFileAction
  useEffect(() => {
    const api = window.api
    if (!api?.files || !api?.app) return
    let disposed = false
    let queue = Promise.resolve()
    let saving: Promise<boolean> | null = null
    const report = (error: unknown) => {
      const message = error instanceof Error ? error.message : String(error)
      console.error('Cellar file operation:', error)
      void api.app.showError(message).catch(() => {})
    }
    let lastTitle = ''
    const syncTitle = () => {
      const state = useDoc.getState()
      const title = state.filePath ? undefined : recoveredName(state.workbook) ?? undefined
      const key = JSON.stringify([state.filePath, state.dirty, title])
      if (key === lastTitle) return
      lastTitle = key
      api.app.setTitle({ path: state.filePath, dirty: state.dirty, title })
    }
    const save = (saveAs = false): Promise<boolean> => {
      if (saving) return saving
      saving = (async () => {
        if (await beforeAction.current?.() === false) return false
        const state = useDoc.getState(), wb = state.workbook, version = state.version
        let path = workbookPath(state.filePath)
        if (saveAs || !path) {
          // A recovered workbook suggests its original location; the user confirms it in Save As.
          const suggested = state.filePath ? state.filePath.replace(/\.(csv|tsv)$/i, '.xlsx') : recoverySuggestedPath(wb)
          path = await api.files.saveAsDialog(suggested) ?? undefined
          if (!path) return false
        }
        const bytes = await exportXlsx(wb)
        const savedPath = await api.files.save(bytes, path)
        if (!savedPath) return false
        const current = useDoc.getState()
        // Never mark edits made during async export/write as saved.
        if (current.workbook !== wb) return false
        if (current.version === version) current.markSaved(savedPath)
        else useDoc.setState({ filePath: savedPath, dirty: true })
        syncTitle()
        return !useDoc.getState().dirty
      })().finally(() => { saving = null })
      return saving
    }
    const open = async (path?: string) => {
      path ??= await api.files.openDialog() ?? undefined
      if (!path) return
      const bytes = await api.files.read(path)
      const wb = /\.(csv|tsv)$/i.test(path)
        ? importCsv(bytes, { sheetName: filename(path).replace(/\.[^.]+$/, '').replace(/[\\/?*[\]:]/g, '_').slice(0, 31) || 'Sheet1', delimiter: /\.tsv$/i.test(path) ? '\t' : undefined })
        : await importXlsx(bytes)
      if (!await api.app.confirmReplace() || disposed) return
      useDoc.getState().setWorkbook(wb, path)
      syncTitle()
    }
    const run = async (command: AppCommand) => {
      switch (command) {
        case 'file.new': await api.app.newWindow(); break
        case 'file.open': await open(); break
        case 'file.save': await save(); break
        case 'file.saveAs': await save(true); break
        case 'file.exportCsv': {
          if (await beforeAction.current?.() === false) break
          const state = useDoc.getState()
          const text = exportCsv(state.workbook, state.activeSheetId, { bom: true })
          await api.files.exportCsv(text, state.filePath?.replace(/\.[^.]+$/, '.csv'))
          break
        }
        case 'file.close': if (await beforeAction.current?.() !== false) api.app.close(); break
        // Ctrl+P opens File › Print (settings + preview), like Excel; printing happens from there.
        case 'file.print': if (await beforeAction.current?.() !== false) useUi.getState().set({ backstage: 'print', menu: null }); break
        case 'file.exportPdf': if (await beforeAction.current?.() !== false) await exportPdf({ what: 'active' }); break
      }
    }
    const enqueue = (work: () => Promise<unknown>) => { queue = queue.then(async () => { if (!disposed) await work() }).catch(report) }
    const command = (cmd: AppCommand) => { if (cmd.startsWith('file.')) enqueue(() => run(cmd)) }
    const offCommand = api.app.onCommand(command)
    // Save requests bypass the ordinary command queue: confirmReplace may itself
    // be waiting for this response, so queuing it would deadlock.
    const offDirty = api.app.onDirtyQuery(query => {
      if (query.action === 'query') void Promise.resolve().then(() => beforeAction.current?.()).then(committed => {
        api.app.respondDirtyQuery(query.id, { dirty: committed === false || useDoc.getState().dirty })
      }).catch(error => { report(error); api.app.respondDirtyQuery(query.id, { dirty: true }) })
      else void save().then(saved => api.app.respondDirtyQuery(query.id, { dirty: useDoc.getState().dirty, saved })).catch(error => {
        report(error); api.app.respondDirtyQuery(query.id, { dirty: useDoc.getState().dirty, saved: false })
      })
    })
    const offOpen = api.app.onOpenFile(path => enqueue(() => open(path)))
    // File › Open › Recent dispatches this with an absolute path.
    const onOpenPath = (e: Event) => { const path = (e as CustomEvent<unknown>).detail; if (typeof path === 'string' && path) enqueue(() => open(path)) }
    window.addEventListener('cellar:open-path', onOpenPath)
    const offDoc = useDoc.subscribe(syncTitle)
    const custom = (event: Event) => { const cmd = (event as CustomEvent<AppCommand>).detail; if (typeof cmd === 'string') command(cmd) }
    const drag = (event: DragEvent) => { if (event.dataTransfer?.types.includes('Files')) event.preventDefault() }
    const drop = (event: DragEvent) => {
      if (!event.dataTransfer?.files.length) return
      event.preventDefault(); event.stopPropagation()
      for (const file of Array.from(event.dataTransfer.files)) {
        const path = api.files.pathForFile(file)
        if (/\.(xlsx|csv|tsv)$/i.test(path)) enqueue(() => open(path))
      }
    }
    window.addEventListener('cellar:command', custom)
    window.addEventListener('dragover', drag, true)
    window.addEventListener('drop', drop, true)
    syncTitle()
    return () => {
      disposed = true; offCommand(); offDirty(); offOpen(); offDoc(); window.removeEventListener('cellar:open-path', onOpenPath)
      window.removeEventListener('cellar:command', custom)
      window.removeEventListener('dragover', drag, true)
      window.removeEventListener('drop', drop, true)
    }
  }, [])
}

/** Browser-only preview can create a workbook without an Electron bridge. */
export function newLocalWorkbook(): void { useDoc.getState().setWorkbook(new Workbook(), null) }
