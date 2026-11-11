/**
 * Printing and PDF export. The renderer lays the pages out itself (src/renderer/src/print) into a
 * print-only root (shown by @media print, with one CSS @page per paper size), so the system print
 * dialog and printToPDF output exactly the pages shown in File › Print. Printing from the visible
 * window, rather than a hidden one, also keeps the macOS print sheet attached to a real window.
 */
import { app, dialog, ipcMain, shell } from 'electron'
import { writeFileAtomic } from './io/atomicFile'
import { basename, extname, join } from 'node:path'
import { ipcOwner as owner } from './security'

export interface PrintJob {
  /** Paper of the first page, for the printer driver ("Letter", "A4", … or microns). */
  pageSize?: string | { width: number; height: number }
  landscape?: boolean
  copies?: number
}

const NAMED = new Set(['A0', 'A1', 'A2', 'A3', 'A4', 'A5', 'A6', 'Legal', 'Letter', 'Tabloid', 'Ledger'])
function pageSize(v: PrintJob['pageSize']): Electron.WebContentsPrintOptions['pageSize'] | undefined {
  if (typeof v === 'string') return NAMED.has(v) ? v as 'A4' : undefined
  if (v && Number.isFinite(v.width) && Number.isFinite(v.height) && v.width >= 25400 && v.height >= 25400) return { width: Math.round(v.width), height: Math.round(v.height) }
  return undefined
}

export function registerPrintIpc(): void {
  ipcMain.handle('print:print', async (event, job: PrintJob = {}) => {
    const win = owner(event)
    const copies = Number.isInteger(job.copies) && job.copies! > 0 && job.copies! <= 999 ? job.copies : 1
    const size = pageSize(job.pageSize)
    return new Promise<boolean>((resolve, reject) => {
      win.webContents.print({ silent: false, printBackground: true, copies, landscape: !!job.landscape, margins: { marginType: 'none' }, ...(size ? { pageSize: size } : {}) },
        (ok, reason) => ok ? resolve(true) : reason === 'cancelled' || reason === 'Print job canceled' ? resolve(false) : reject(new Error(reason || 'Printing failed')))
    })
  })
  ipcMain.handle('print:pdf', async (event, options: { suggestedName?: string; openAfter?: boolean } = {}) => {
    const win = owner(event)
    const raw = typeof options.suggestedName === 'string' ? basename(options.suggestedName).replace(/\.[^.]*$/, '') : ''
    const name = (raw.replace(/[<>:"/\\|?*\u0000-\u001f]/g, '_').slice(0, 120) || 'Book1') + '.pdf'
    const result = await dialog.showSaveDialog(win, { title: 'Export to PDF', defaultPath: join(app.getPath('documents'), name), filters: [{ name: 'PDF', extensions: ['pdf'] }], properties: ['showOverwriteConfirmation', 'createDirectory'] })
    if (result.canceled || !result.filePath) return null
    const target = extname(result.filePath).toLowerCase() === '.pdf' ? result.filePath : result.filePath + '.pdf'
    const data = await win.webContents.printToPDF({ printBackground: true, preferCSSPageSize: true, margins: { top: 0, bottom: 0, left: 0, right: 0 } })
    // Atomic: a failed write (disk full, locked file) keeps any existing PDF intact.
    try { await writeFileAtomic(target, data) } catch (error) {
      const code = (error as NodeJS.ErrnoException).code
      throw new Error(`Could not save "${target}". ${code === 'EBUSY' || code === 'EPERM' || code === 'EACCES' ? 'The file is open in another application or the folder is read-only.' : (error as Error).message}`, { cause: error })
    }
    if (options.openAfter) void shell.openPath(target)
    return target
  })
}
