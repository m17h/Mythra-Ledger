import { describe, expect, it, vi } from 'vitest'
import { Workbook } from '@core/model/workbook'
import { exportXlsx } from '@core/io/xlsx'
import { inlineScan, type ScanRunner } from '@core/io/fastImport'
import { FormulaEngine } from '@core/engine/engine'
import { cancelOpen, DocumentLoadingError, isDocumentLoading, openXlsxProgressive } from './openWorkbook'
import { isEnabled, register, run } from '../commands/registry'
import { READ_ONLY_HINT } from './loadingState'

async function bytesOf(rows = 500): Promise<Uint8Array> {
  const wb = new Workbook()
  const s = wb.sheets[0]
  // Real Cellar files carry computed caches (and are trusted on open).
  wb.loadWithoutRollback(() => { for (let r = 0; r < rows; r++) { wb.setCell(s.id, r, 0, { value: r }); wb.setCell(s.id, r, 1, { value: r * 2, formula: `A${r + 1}*2` }) } })
  return exportXlsx(wb)
}

function hooks() {
  return { show: vi.fn(), refresh: vi.fn(), complete: vi.fn(), restore: vi.fn(), status: vi.fn() }
}

describe('progressive open', () => {
  it('cancels a silent/stopped scanner and wakes the pending consumer', async () => {
    const stop = vi.fn(), h = hooks()
    const opened = openXlsxProgressive(new Uint8Array(), 'Silent.xlsx', h, () => ({ cancel: stop }))
    cancelOpen()
    await expect(opened).resolves.toBeNull()
    expect(stop).toHaveBeenCalled()
    expect(isDocumentLoading()).toBe(false)
  })

  it('does not return a workbook if cancelled during classic fallback', async () => {
    const h = hooks(), bytes = await bytesOf(10)
    let openings = 0
    h.status.mockImplementation((text: string | null) => { if (text === 'Opening Fallback.xlsx…' && ++openings === 2) cancelOpen() })
    const scan: ScanRunner = (_bytes, onMessage) => {
      queueMicrotask(() => onMessage({ type: 'error', message: 'Injected worker failure' }))
      return { cancel() {} }
    }
    await expect(openXlsxProgressive(bytes, 'Fallback.xlsx', h, scan)).resolves.toBeNull()
    expect(h.complete).not.toHaveBeenCalled()
  })
  // Past any read-only hint an earlier test left showing (it holds back progress text for 2.5 s).
  let skips = 0
  const later = () => { const t = Date.now() + 10_000 * ++skips; return vi.spyOn(Date, 'now').mockReturnValue(t) }

  it('shows the first screen read-only, then completes with a real engine', async () => {
    const h = hooks()
    let duringLoad: unknown = null
    h.show.mockImplementation((wb: Workbook) => {
      expect(isDocumentLoading()).toBe(true)
      try { wb.setCell(wb.sheets[0].id, 0, 5, { value: 1 }) } catch (e) { duringLoad = e }
    })
    const wb = await openXlsxProgressive(await bytesOf(), 'Book.xlsx', h, inlineScan)
    expect(duringLoad).toBeInstanceOf(DocumentLoadingError)
    expect(h.show).toHaveBeenCalledOnce()
    expect(h.complete).toHaveBeenCalledWith(wb)
    expect(wb!.engine).toBeInstanceOf(FormulaEngine)
    expect(wb!.sheets[0].getValue(499, 1)).toBe(998)
    // Editable again.
    wb!.setCell(wb!.sheets[0].id, 0, 5, { value: 1 })
    expect(wb!.sheets[0].getValue(0, 5)).toBe(1)
    expect(isDocumentLoading()).toBe(false)
    expect(h.status).toHaveBeenLastCalledWith(null)
  })

  it('disables mutating commands while loading and explains why', async () => {
    const ran: string[] = []
    register([{ id: 'edit.paste', label: 'Paste', run: () => { ran.push('paste') } }, { id: 'edit.copy', label: 'Copy', run: () => { ran.push('copy') } }, { id: 'view.zoomIn', label: 'Zoom', run: () => { ran.push('zoom') } }])
    const h = hooks()
    let during: [boolean, boolean, boolean] = [true, true, true]
    h.show.mockImplementation(() => {
      during = [isEnabled('edit.paste'), isEnabled('edit.copy'), isEnabled('view.zoomIn')]
      expect(run('edit.paste')).toBe(false)
      run('edit.copy')
    })
    await openXlsxProgressive(await bytesOf(), 'Book.xlsx', h, inlineScan)
    expect(during).toEqual([false, true, true])
    expect(ran).toEqual(['copy'])
    expect(h.status).toHaveBeenCalledWith(READ_ONLY_HINT)
    expect(isEnabled('edit.paste')).toBe(true)
  })

  it('cancel restores the previous document', async () => {
    const h = hooks()
    h.show.mockImplementation(() => cancelOpen())
    const wb = await openXlsxProgressive(await bytesOf(), 'Book.xlsx', h, inlineScan)
    expect(wb).toBeNull()
    expect(h.restore).toHaveBeenCalledOnce()
    expect(h.complete).not.toHaveBeenCalled()
  })

  it('stays read-only while the engine builds cooperatively, then completes', async () => {
    const clock = later()
    try {
    const h = hooks()
    let shownWb: Workbook | null = null
    h.show.mockImplementation((wb: Workbook) => { shownWb = wb })
    let calcBlocked: unknown = null
    h.status.mockImplementation((text: string | null) => {
      if (calcBlocked || !text?.startsWith('Calculating') || !shownWb) return
      expect(isDocumentLoading()).toBe(true)
      expect(isEnabled('edit.paste')).toBe(false)
      try { shownWb.setCell(shownWb.sheets[0].id, 0, 5, { value: 1 }) } catch (e) { calcBlocked = e }
    })
    let readyAtComplete = false
    h.complete.mockImplementation((wb: Workbook) => {
      const eng = wb.engine as FormulaEngine
      void eng.whenReady.then(() => { readyAtComplete = true })
    })
    const wb = await openXlsxProgressive(await bytesOf(3000), 'Book.xlsx', h, inlineScan)
    await Promise.resolve()
    expect(calcBlocked).toBeInstanceOf(DocumentLoadingError)
    expect(readyAtComplete).toBe(true)
    expect(wb!.engine).toBeInstanceOf(FormulaEngine)
    expect(h.status.mock.calls.some(([t]) => typeof t === 'string' && t.startsWith('Calculating Book.xlsx'))).toBe(true)
    // Edits recalculate through the finished graph.
    wb!.setCell(wb!.sheets[0].id, 0, 0, { value: 50 })
    expect(wb!.sheets[0].getValue(0, 1)).toBe(100)
    expect(isDocumentLoading()).toBe(false)
    } finally { clock.mockRestore() }
  })

  it('cancel during the calculation phase stops the build and restores the previous document', async () => {
    const clock = later()
    try {
    const h = hooks()
    let shownWb: Workbook | null = null
    h.show.mockImplementation((wb: Workbook) => { shownWb = wb })
    h.status.mockImplementation((text: string | null) => { if (text?.startsWith('Calculating')) cancelOpen() })
    const wb = await openXlsxProgressive(await bytesOf(3000), 'Book.xlsx', h, inlineScan)
    expect(wb).toBeNull()
    expect(h.restore).toHaveBeenCalledOnce()
    expect(h.complete).not.toHaveBeenCalled()
    expect(isDocumentLoading()).toBe(false)
    // The discarded workbook's build was stopped: whenReady settles without finishing.
    await (shownWb!.engine as FormulaEngine).whenReady
    } finally { clock.mockRestore() }
  })

  it('falls back to the classic importer when the fast path fails', async () => {
    const h = hooks()
    const broken: ScanRunner = (_b, onMessage) => { queueMicrotask(() => onMessage({ type: 'error', message: 'boom' })); return { cancel() {} } }
    const warn = vi.spyOn(console, 'warn').mockImplementation(() => {})
    const wb = await openXlsxProgressive(await bytesOf(20), 'Book.xlsx', h, broken)
    warn.mockRestore()
    expect(wb!.sheets[0].getValue(19, 0)).toBe(19)
  })
})
