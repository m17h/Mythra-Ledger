import { useEffect, useRef } from 'react'
import { Workbook } from '@core/model/workbook'
import { exportXlsx } from '@core/io/xlsx'
import { exportLeanPackage } from '@core/io/save/prepare'
import { cancelOpen, isDocumentLoading, openXlsxProgressive } from './openWorkbook'
import { backgroundSave, releaseMirror, type HostBridge } from './backgroundSave'
import { importCsv, exportCsv } from '@core/io/csv'
import { useDoc } from '@renderer/state/doc'
import { useUi } from '@renderer/state/ui'
import { recoverySuggestedPath, renewRecoveryCopy, untitledName } from '@renderer/recovery/autorecover'
import { confirmSave, copyPath, documentFacts, macroPath, nameFromTemplate, noteOpened, samePath, templateName } from './fidelity'
import { FOREIGN, isOpenable, stripExtension, TEMPLATE, TEXT_TABLE, workbookFormat, WORKBOOK } from '../../../shared/fileTypes'
import { confirmPlain, encryptWith, isEncrypted, lockArg, setLock, unlock } from './lock'
import type { OdsExport } from '@core/io/foreign/odsExport'
import { clearForeign, isForeign, listed, markForeign, readable } from './foreign'
import { askReadOnly, clearReadOnly, isReadOnly } from './readOnly'
import { exportPdf } from '@renderer/print/printJob'
import type { AppCommand } from '../../../shared/appCommands'
import { hostFor, isStaleReplica } from '@renderer/host/current'
import { openInHost } from '@renderer/host/session'
import { documentOpened, placeWorkbook } from '../data/links'
import { noteWindows, showAsSaved } from '../windows/fileWindows'
import { isQuitPending, withQuitWork } from '../lifecycle/quitGate'

const filename = (path: string) => path.split(/[\\/]/).at(-1) ?? path
const workbookPath = (path: string | null) => path && WORKBOOK.test(path) ? path : undefined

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
      console.error('Mythra Ledger file operation:', error)
      void api.app.showError(message).catch(() => {})
    }
    let lastTitle = ''
    const syncTitle = () => {
      const state = useDoc.getState()
      const title = state.filePath ? undefined : untitledName(state.workbook) ?? undefined
      const readOnly = isReadOnly(state.workbook) || undefined
      const key = JSON.stringify([state.filePath, state.dirty, title, state.version, readOnly])
      if (key === lastTitle) return
      lastTitle = key
      api.app.setTitle({ path: state.filePath, dirty: state.dirty, title, revision: state.version, readOnly })
    }
    /** What Save As starts with: the document's own name, with the type it needs. */
    const suggestedPath = async (wb: Workbook, filePath: string | null): Promise<string | undefined> => {
      if (filePath && (FOREIGN.test(filePath) || isForeign(wb))) return `${stripExtension(filePath)}${isForeign(wb) && WORKBOOK.test(filePath) ? ' - Copy' : ''}.${(await documentFacts(wb)).macros ? 'xlsm' : 'xlsx'}`
      if (filePath) return filePath.replace(TEXT_TABLE, '.xlsx')
      const recovered = recoverySuggestedPath(wb)
      if (recovered) return recovered
      const name = templateName(wb), { macros } = await documentFacts(wb)
      return name || macros ? `${name ?? 'Book1'}.${macros ? 'xlsm' : 'xlsx'}` : undefined
    }
    let queued: Promise<boolean> | null = null
    // Older bridges (and unit-test mocks) have no io-host channel.
    const hasHost = () => typeof (api.files as { saveHost?: unknown }).saveHost === "function"
    let savedNoteTimer: ReturnType<typeof setTimeout> | undefined
    let saveNotice: string | null = null
    const status = (text: string | null) => {
      if (text === 'Saving…') saveNotice = null
      if (text === 'Saved' && saveNotice) text = saveNotice
      clearTimeout(savedNoteTimer)
      const ui = useUi.getState()
      if (text) ui.set({ status: text })
      else if (ui.status === 'Saving…' || ui.status === 'Saved') ui.set({ status: null })
      if (text === 'Saved') savedNoteTimer = setTimeout(() => status(null), 2000)
    }
    /** One save in flight plus at most one queued (it snapshots when it starts). */
    const save = (saveAs = false): Promise<boolean> => {
      if (saving) return (queued ??= saving.catch(() => false).then(() => { queued = null; return save(saveAs) }))
      saving = (async () => {
        performance.mark('cellar-save-start')
        if (await beforeAction.current?.() === false) return false
        // Which sheet, cells and places the windows show goes into the file; a save never fails for it.
        await noteWindows(useDoc.getState().workbook).catch((e) => console.warn('Could not note how the workbook is shown:', e))
        const state = useDoc.getState(), wb = state.workbook, version = state.version
        // A file of another format is not written over, even when it is called .xlsx.
        let path = isForeign(wb) ? undefined : workbookPath(state.filePath)
        const readOnly = isReadOnly(wb)
        if (saveAs || !path || readOnly) {
          // A recovered workbook suggests its original location; the user confirms it in Save As.
          path = await api.files.saveAsDialog(readOnly && state.filePath && !isForeign(wb) ? copyPath(state.filePath) : await suggestedPath(wb, state.filePath)) ?? undefined
          if (!path) return false
          // The document may have been replaced while the dialog was open: this save is for the
          // workbook it started on, and that one is gone. Never write the replacement here.
          if (useDoc.getState().workbook !== wb) return false
          if (isForeign(wb) && samePath(state.filePath, path)) throw new Error('This file holds a workbook of another format, which cannot be written. Save it under another name.')
          if (readOnly && samePath(state.filePath, path)) throw new Error('This workbook was opened read-only. Save it under another name.')
        }
        // Ask before a save that would cost content of the opened file (rare: files/fidelity.ts).
        for (let answer = await confirmSave(wb, path, state.filePath); answer !== 'save'; answer = await confirmSave(wb, path, state.filePath)) {
          if (answer === 'cancel' || useDoc.getState().workbook !== wb) return false
          const next: string | null = await api.files.saveAsDialog(state.filePath && path === state.filePath ? copyPath(path) : macroPath(path))
          if (!next) return false
          path = next
        }
        if (useDoc.getState().workbook !== wb) return false
        // Links in or below the folder of the file are written relative to it.
        if (wb.links?.length) await placeWorkbook(wb, path)
        const format = workbookFormat(path), lock = lockArg(wb)
        // The password was changed while this save was writing: the file still has the old one.
        const relocked = () => { if (lockArg(wb)[0] !== lock[0]) useDoc.getState().markUnsaved() }
        const docEpoch = hostFor(wb)?.epoch
        // Background save through the io-host: the saved revision (snapshot token), not the
        // current one, becomes clean, so edits made while it writes stay dirty.
        if (hasHost()) {
          status('Saving…')
          try {
            const outcome = await backgroundSave(wb, path, api.files as HostBridge)
            if (outcome.kind === 'cancelled') { status(null); return false }
            if (outcome.kind === 'saved') {
              const current = useDoc.getState()
              if (current.workbook !== wb) { status(null); return false }
              clearReadOnly(wb)
              clearForeign(wb)
              current.markSaved(outcome.path, outcome.token)
              relocked()
              syncTitle()
              status('Saved')
              performance.mark('cellar-save-done')
              return !useDoc.getState().dirty
            }
            console.warn('Background save unavailable, saving directly:', outcome.reason)
          } catch (error) { status(null); throw error }
        }
        // Fallback (no io-host): lean package built in the renderer, native zip in main; ExcelJS bytes
        // only for bridges without savePackage.
        const token = wb.historyToken
        // DocumentHost: the replica is partial; the bytes come from the host, for the same document.
        const docHost = hostFor(wb)
        if (isStaleReplica(wb) || (docHost && docHost.epoch !== docEpoch)) { status(null); return false }
        const savedPath = docHost
          ? await api.files.save(await docHost.query<Uint8Array>('exportXlsx', { format }, undefined, docEpoch), path, ...lock)
          : api.files.savePackage
            ? await api.files.savePackage(await exportLeanPackage(wb, undefined, format), path, ...lock)
            : await api.files.save(await exportXlsx(wb, { format }), path, ...lock)
        status(null)
        if (!savedPath) return false
        const current = useDoc.getState()
        // Never mark edits made during async export/write as saved.
        if (current.workbook !== wb) return false
        clearReadOnly(wb)
        clearForeign(wb)
        if (current.version === version) current.markSaved(savedPath)
        else if (hasHost()) current.markSaved(savedPath, token)
        else useDoc.setState({ filePath: savedPath, dirty: true })
        relocked()
        syncTitle()
        return !useDoc.getState().dirty
      })().finally(() => {
        saving = null
        const s = useDoc.getState()
        if (s.workbook.links?.length) void placeWorkbook(s.workbook, s.filePath).catch(() => {})
      })
      return saving
    }
    /** A template opens as a new workbook without a file, named after it. */
    const startFromTemplate = (wb: Workbook, path: string) => {
      nameFromTemplate(wb, stripExtension(filename(path)))
      useDoc.getState().setWorkbook(wb, null)
    }
    const afterOpen = (wb: Workbook, path: string, lost?: string[]) => {
      if (lost) markForeign(wb)
      void noteOpened(wb, lost)
      documentOpened(wb, path)
      showAsSaved(wb)
      // A template opens as a new workbook: there is no file to write to.
      if (!TEMPLATE.test(path)) void askReadOnly(wb, filename(path)).catch(report)
    }
    const open = async (path?: string) => {
      performance.mark('cellar-open-start')
      path ??= await api.files.openDialog() ?? undefined
      if (!path) return
      const file = await unlock(await api.files.read(path), filename(path))
      if (!file || disposed) return
      const { lock } = file, { bytes, lost } = TEXT_TABLE.test(path) ? { bytes: file.bytes } : await readable(file.bytes, filename(path))
      if (disposed) return
      const docHost = hostFor(useDoc.getState().workbook)
      if (docHost) {
        // DocumentHost: import and calculate in the document worker; the UI gets the first screen.
        if (!await api.app.confirmReplace() || disposed) return
        const csv = TEXT_TABLE.test(path)
        const sheetName = filename(path).replace(/\.[^.]+$/, '').replace(/[\\/?*[\]:]/g, '_').slice(0, 31) || 'Sheet1'
        const opened = await openInHost(csv ? 'csv' : 'xlsx', bytes, { name: filename(path), filePath: path, sheetName, delimiter: /\.tsv$/i.test(path) ? '\t' : undefined })
        if (!opened || disposed) { syncTitle(); return }
        setLock(useDoc.getState().workbook, lock)
        if (TEMPLATE.test(path)) startFromTemplate(useDoc.getState().workbook, path)
        else useDoc.getState().markSaved(path)
        syncTitle()
        performance.mark('cellar-open-loaded')
        if (!csv) afterOpen(useDoc.getState().workbook, path, lost)
        return
      }
      if (TEXT_TABLE.test(path)) {
        const wb = importCsv(bytes, { sheetName: filename(path).replace(/\.[^.]+$/, '').replace(/[\\/?*[\]:]/g, '_').slice(0, 31) || 'Sheet1', delimiter: /\.tsv$/i.test(path) ? '\t' : undefined })
        if (!await api.app.confirmReplace() || disposed) return
        useDoc.getState().setWorkbook(wb, path)
        syncTitle()
        return
      }
      // xlsx: confirm first, then show the first screen while the rest streams in (read-only).
      if (!await api.app.confirmReplace() || disposed) return
      const target = path, template = TEMPLATE.test(path)
      const before = useDoc.getState()
      const previous = { wb: before.workbook, path: before.filePath, dirty: before.dirty }
      const bump = () => useDoc.setState(st => ({ version: st.version + 1, layoutVersion: st.layoutVersion + 1 }))
      const wb = await openXlsxProgressive(bytes, filename(target), {
        show: w => { setLock(w, lock); if (template) startFromTemplate(w, target); else useDoc.getState().setWorkbook(w, target); syncTitle(); performance.mark('cellar-open-first-screen') },
        refresh: bump,
        complete: w => { if (useDoc.getState().workbook === w) { if (!template) useDoc.getState().markSaved(target); bump(); syncTitle() }; performance.mark('cellar-open-loaded') },
        restore: () => { useDoc.getState().setWorkbook(previous.wb, previous.path, { unsaved: previous.dirty }); syncTitle() },
        status: text => useUi.getState().set({ status: text })
      })
      if (!wb || disposed) return
      setLock(wb, lock)
      if (useDoc.getState().workbook !== wb) { if (template) startFromTemplate(wb, target); else useDoc.getState().setWorkbook(wb, target); syncTitle() }
      afterOpen(wb, path, lost)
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
          if (!await confirmPlain(state.workbook, 'A CSV file')) break
          const docHost = hostFor(state.workbook)
          const text = docHost
            ? await docHost.query<string>('exportCsv', { bom: true })
            : exportCsv(state.workbook, state.activeSheetId, { bom: true })
          await api.files.exportCsv(text, state.filePath?.replace(/\.[^.]+$/, '.csv'))
          break
        }
        case 'file.exportOds': {
          if (await beforeAction.current?.() === false) break
          const state = useDoc.getState(), wb = state.workbook
          if (!await confirmPlain(wb, 'An OpenDocument file')) break
          const docHost = hostFor(wb)
          const { bytes, lost } = docHost
            ? await docHost.query<OdsExport>('exportOds')
            : await (await import('@core/io/foreign/odsExport')).exportOds(wb, { activeSheetId: state.activeSheetId })
          const path = await api.files.exportOds(bytes, state.filePath?.replace(/\.[^.]+$/, '.ods'))
          if (path && lost.length) useUi.getState().set({ notice: { text: `Not in the OpenDocument file: ${listed(lost)}.` } })
          break
        }
        case 'file.close': if (await beforeAction.current?.() !== false) api.app.close(); break
        // Ctrl+P opens File › Print (settings + preview), like Excel; printing happens from there.
        case 'file.print': if (await beforeAction.current?.() !== false) useUi.getState().set({ backstage: 'print', menu: null }); break
        case 'file.exportPdf': if (await beforeAction.current?.() !== false) await exportPdf({ what: 'active' }); break
        case 'file.encrypt': {
          const wb = useDoc.getState().workbook
          useUi.getState().openDialog({ type: 'encrypt', encrypted: isEncrypted(wb), submit: async (password) => { await encryptWith(wb, password); void renewRecoveryCopy(wb).catch(report) } })
          break
        }
      }
    }
    const enqueue = (work: () => Promise<unknown>) => { queue = queue.then(async () => { if (!disposed) await work() }).catch(report) }
    // Opening another file while one is still loading supersedes it: the running open (which holds
    // the queue) is cancelled once the new path is known, then the new one runs.
    const requestOpen = (path?: string) => {
      if (!isDocumentLoading()) return enqueue(() => open(path))
      void (async () => {
        const target = path ?? await api.files.openDialog() ?? undefined
        if (!target || disposed) return
        cancelOpen()
        enqueue(() => open(target))
      })().catch(report)
    }
    const command = (cmd: AppCommand) => {
      if (isQuitPending()) return
      if (cmd === 'file.open') requestOpen()
      else if (cmd.startsWith('file.')) enqueue(() => run(cmd))
    }
    const offCommand = api.app.onCommand(command)
    // Save requests bypass the ordinary command queue: confirmReplace may itself
    // be waiting for this response, so queuing it would deadlock.
    const offDirty = api.app.onDirtyQuery(query => {
      if (query.action === 'query') void withQuitWork(async () => { await (queued ?? saving)?.catch(() => {}); return beforeAction.current?.() }).then(async committed => {
        // DocumentHost: commands still queued on the host may change the document; wait for them
        // (ordered barrier) so history and dirty state are current. Still pending = dirty.
        const host = hostFor(useDoc.getState().workbook)
        const settled = host ? await host.barrier() : true
        api.app.respondDirtyQuery(query.id, { dirty: committed === false || !settled || useDoc.getState().dirty, revision: useDoc.getState().version })
      }).catch(error => { report(error); api.app.respondDirtyQuery(query.id, { dirty: true }) })
      else void withQuitWork(() => save()).then(saved => api.app.respondDirtyQuery(query.id, { dirty: useDoc.getState().dirty, saved, revision: useDoc.getState().version })).catch(error => {
        report(error); api.app.respondDirtyQuery(query.id, { dirty: useDoc.getState().dirty, saved: false })
      })
    })
    const offOpen = api.app.onOpenFile(path => requestOpen(path))
    const notice = (event: MessageEvent) => {
      if (event.source !== window || typeof event.data?.cellarIoSaveNotice !== 'string') return
      saveNotice = event.data.cellarIoSaveNotice
      status(saveNotice)
    }
    window.addEventListener('message', notice)
    // File › Open › Recent dispatches this with an absolute path.
    const onOpenPath = (e: Event) => { const path = (e as CustomEvent<unknown>).detail; if (typeof path === 'string' && path) requestOpen(path) }
    window.addEventListener('cellar:open-path', onOpenPath)
    const offDoc = useDoc.subscribe((s, prev) => {
      syncTitle()
      if (s.workbook === prev.workbook) return
      releaseMirror(prev.workbook, api.files as HostBridge)
      if (useUi.getState().notice) useUi.getState().set({ notice: null }) // it was about the other document
    })
    const custom = (event: Event) => { const cmd = (event as CustomEvent<AppCommand>).detail; if (typeof cmd === 'string') command(cmd) }
    const drag = (event: DragEvent) => { if (event.dataTransfer?.types.includes('Files')) event.preventDefault() }
    const drop = (event: DragEvent) => {
      if (!event.dataTransfer?.files.length) return
      event.preventDefault(); event.stopPropagation()
      for (const file of Array.from(event.dataTransfer.files)) {
        const path = api.files.pathForFile(file)
        if (isOpenable(path)) requestOpen(path)
      }
    }
    window.addEventListener('cellar:command', custom)
    const escape = (event: KeyboardEvent) => { if (event.key === 'Escape' && isDocumentLoading()) { event.preventDefault(); event.stopPropagation(); cancelOpen() } }
    window.addEventListener('keydown', escape, true)
    window.addEventListener('dragover', drag, true)
    window.addEventListener('drop', drop, true)
    syncTitle()
    return () => {
      disposed = true; offCommand(); offDirty(); offOpen(); offDoc(); window.removeEventListener('cellar:open-path', onOpenPath)
      window.removeEventListener('message', notice)
      window.removeEventListener('cellar:command', custom)
      window.removeEventListener('keydown', escape, true)
      window.removeEventListener('dragover', drag, true)
      window.removeEventListener('drop', drop, true)
    }
  }, [])
}

/** Browser-only preview can create a workbook without an Electron bridge. */
export function newLocalWorkbook(): void { useDoc.getState().setWorkbook(new Workbook(), null) }
