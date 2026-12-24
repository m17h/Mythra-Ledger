/**
 * Background save, renderer side: take a revision-consistent snapshot synchronously (cheap), then
 * build the request for the io-host cooperatively.
 *
 *   const job = beginHostSave(wb, mirror)   // sync: O(dirty blocks) + clone of non-cell state
 *   const request = await job.request()     // async, yields: encode dirty blocks + package skeleton
 *   ... send; on success job.commit(), on failure job.abandon()
 *
 * Big sheets (more than exportLimits.largeSheetCells cells) are "host sheets": their <sheetData>
 * is written by the io-host from encoded blocks. Everything else — styles, small sheets, notes,
 * charts, the Cellar sidecar — is the regular exporter's output over a stand-in workbook that
 * holds the snapshot of the non-cell state.
 */
import { Workbook } from '../../model/workbook'
import { Sheet } from '../../model/sheet'
import { copyNativeExtras, knownSpills, exportXlsxParts, type HostSheet } from '../xlsx'
import { exportLimits, yieldToEventLoop } from '../sheetWriter'
import type { SaveMirror, MirrorSnapshot, SheetSnapshot } from './mirror'
import type { BlockRef } from './assemble'
import { exportLeanParts, leanUnsupported } from './leanPackage'
import type { FileFormat } from '../preserve/save'

export interface HostSaveRequestData {
  docId: string
  parts: Awaited<ReturnType<typeof exportXlsxParts>>
  hostSheets: HostSheet[]
  blocks: Record<string, BlockRef[]>
}

export interface HostSaveJob {
  /** History position of the snapshot: what becomes "saved" when the write succeeds. */
  token: object
  request(): Promise<HostSaveRequestData>
  commit(): void
  abandon(): void
}

/** Stand-in workbook with the snapshot of everything except big sheets' cells. */
export function standIn(wb: Workbook, host: Set<string>): Workbook {
  const s = new Workbook({ empty: true })
  ;(s as { styles: Workbook['styles'] }).styles = wb.styles // append-only, frozen entries
  s.props = structuredClone(wb.props)
  s.names = structuredClone(wb.names)
  s.links = wb.links // replaced, never edited
  s.folder = wb.folder
  s.online = wb.online
  s.preserved = wb.preserved // never edited
  for (const [k, v] of wb.pivotData) s.pivotData.set(k, v)
  s.structuralLog = wb.structuralLog && [...wb.structuralLog]
  for (const sheet of wb.sheets) {
    const copy = new Sheet(sheet.id, sheet.name)
    copy.props = structuredClone(sheet.props)
    for (const [k, v] of sheet.rowHeights) copy.rowHeights.set(k, v)
    for (const [k, v] of sheet.colWidths) copy.colWidths.set(k, v)
    for (const k of sheet.hiddenRows) copy.hiddenRows.add(k)
    for (const k of sheet.hiddenCols) copy.hiddenCols.add(k)
    for (const k of sheet.bestFit) copy.bestFit.add(k)
    for (const [k, v] of sheet.rowStyles) copy.rowStyles.set(k, v)
    for (const [k, v] of sheet.colStyles) copy.colStyles.set(k, v)
    for (const [k, v] of sheet.comments) copy.comments.set(k, { ...v })
    for (const [k, v] of sheet.hyperlinks) copy.hyperlinks.set(k, { ...v })
    if (host.has(sheet.id)) {
      // Host sheets' cells are never iterated by the exporter; chart caches and dynamic-array
      // checks read the live map.
      Object.defineProperty(copy, 'cells', { value: sheet.cells })
    } else for (const [k, c] of sheet.cells) copy.cells.set(k, { ...c }) // own objects: the engine writes values in place
    copyNativeExtras(sheet, copy)
    s.sheets.push(copy)
  }
  return s
}

export function beginHostSave(wb: Workbook, mirror: SaveMirror, opts: { yieldFn?: () => Promise<void>; isHost?: (sheet: Sheet) => boolean; lean?: boolean; budgetMs?: number; format?: FileFormat } = {}): HostSaveJob {
  wb.endTrial()
  // Lean path (no ExcelJS): every sheet's cells come from blocks and the skeleton is hand-written.
  const lean = (opts.lean ?? true) && !opts.isHost && leanUnsupported(wb) === null
  const isHost = lean ? () => true : opts.isHost ?? ((sheet: Sheet) => sheet.cells.size > exportLimits.largeSheetCells)
  // Chart sheets have no cells to write.
  const hostSheets = wb.sheets.filter((s) => !s.props.chartSheet && isHost(s))
  const host = new Set(hostSheets.map(s => s.id))
  const token = wb.historyToken
  const shadow = standIn(wb, host)
  const snap: MirrorSnapshot = mirror.snapshot(hostSheets)
  const yieldFn = opts.yieldFn ?? yieldToEventLoop
  return {
    token,
    request: async () => {
      const sheets: SheetSnapshot[] = await snap.encode(yieldFn, opts.budgetMs)
      const bySheet = new Map(sheets.map(s => [s.sheetId, s]))
      const dynamicFor = (id: string) => {
        const s = bySheet.get(id), sheet = wb.getSheet(id)
        return { dynamic: s?.dynamic ?? [], ranges: { ...(sheet && knownSpills(wb, sheet)), ...s?.ranges }, hasDynamic: s?.hasDynamic ?? false, pictures: s?.pictures ?? [] }
      }
      const blocks = Object.fromEntries(sheets.map(s => [s.sheetId, s.blocks]))
      if (lean) {
        const { parts, hostSheets } = await exportLeanParts(shadow, dynamicFor, { format: opts.format })
        return { docId: mirror.docId, parts, hostSheets, blocks }
      }
      const out: HostSheet[] = []
      const parts = await exportXlsxParts(shadow, { host: { hostSheets: host, out, dynamicFor } })
      return { docId: mirror.docId, parts, hostSheets: out, blocks }
    },
    commit: () => snap.commit(),
    abandon: () => snap.abandon()
  }
}

/**
 * The whole lean package in this thread (no io-host): host sheets assembled inline from a fresh
 * snapshot. For the fallback save when the io-host is unavailable; no ExcelJS involved.
 */
export async function exportLeanPackage(wb: Workbook, yieldFn?: () => Promise<void>, format?: FileFormat): Promise<HostSaveRequestData['parts']> {
  const { SaveMirror } = await import('./mirror')
  const { assembleSheet, HostCache, inlineRenderer } = await import('./assemble')
  const { toFileFormula } = await import('../../engine/fileformat')
  const mirror = new SaveMirror(wb)
  try {
    const job = beginHostSave(wb, mirror, { yieldFn, format })
    const req = await job.request()
    const cache = new HostCache()
    const render = inlineRenderer(toFileFormula)
    return await Promise.all(req.parts.map(async p => {
      if (!p.hostSheet) return p
      const hs = req.hostSheets.find(h => h.sheetId === p.hostSheet)!
      const sheet = await assembleSheet(hs, req.blocks[hs.sheetId] ?? [], cache, render, () => undefined)
      return { name: p.name, data: sheet.chunks }
    }))
  } finally {
    mirror.dispose()
  }
}
