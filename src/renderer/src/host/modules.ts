/**
 * Command modules that can run on the DocumentHost. The UI records calls as
 * `[module, name, ...args]` (see host/cmd.ts); the host resolves them here and runs them against
 * the authoritative workbook. Module names are part of the wire protocol.
 */
import * as commands from '@core/commands'
import * as fill from '@core/commands/fill'
import * as print from '@core/commands/print'
import * as findReplace from '@core/commands/findReplace'
import * as objects from '@core/commands/objects'
import * as charts from '@core/commands/charts'
import * as sparklines from '@core/commands/sparklines'
import * as filter from '../filter/logic'
import { Sheet } from '@core/model/sheet'
import { Workbook } from '@core/model/workbook'

type Fn = (...args: unknown[]) => unknown

/** Workbook mutation methods UI code calls directly (not through a command). */
export const WB_METHODS = [
  'setCell', 'setCellStyleId', 'setRowHeight', 'setColWidth', 'setRowStyle', 'setColStyle', 'setRowHidden', 'setColHidden',
  'setComment', 'setHyperlink', 'setSheetProp', 'removeSheet', 'moveSheet', 'setNames', 'setWorkbookProps', 'insertBand', 'deleteBand'
] as const

const wbModule: Record<string, Fn> = {}
for (const m of WB_METHODS) wbModule[m] = (Workbook.prototype as unknown as Record<string, Fn>)[m]

export const HOST_MODULES: Record<string, Record<string, unknown>> = {
  cmd: commands, fill, print, findReplace, objects, charts, sparklines, filter, wb: wbModule
}

/** Sheet arguments travel by id. */
export interface SheetRef { __sheet: string }
const isSheetRef = (v: unknown): v is SheetRef => !!v && typeof v === 'object' && typeof (v as SheetRef).__sheet === 'string'

export function encodeArg(v: unknown): unknown {
  if (v instanceof Sheet) return { __sheet: v.id } satisfies SheetRef
  if (v instanceof Workbook) throw new Error('A workbook cannot be passed to the document host')
  return v
}

/** Host clipboard snapshot reference (see HostCore.copy). */
export interface ClipRef { __hostClip: number; h: number; w: number; sourceSheetId: string; source: unknown }
export const isClipRef = (v: unknown): v is ClipRef => !!v && typeof v === 'object' && typeof (v as ClipRef).__hostClip === 'number'

export function reviveArgs(wb: Workbook, args: unknown[], clip?: (id: number) => unknown): unknown[] {
  return args.map((a) => {
    if (isClipRef(a)) {
      const data = clip?.(a.__hostClip)
      if (!data) throw new Error('The copied cells are no longer available. Copy them again.')
      return data
    }
    if (a && typeof a === 'object' && !Array.isArray(a) && !isSheetRef(a)) {
      // One level deep: op arguments such as { data: ClipRef, … }.
      let copy: Record<string, unknown> | null = null
      for (const [k, v] of Object.entries(a)) if (isClipRef(v)) (copy ??= { ...(a as Record<string, unknown>) })[k] = reviveArgs(wb, [v], clip)[0]
      if (copy) return copy
    }
    if (!isSheetRef(a)) return a
    const s = wb.getSheet(a.__sheet)
    if (!s) throw new Error(`Unknown sheet id ${a.__sheet}`)
    return s
  })
}

/** Command results back to the UI: Sheets by id, everything else structured-cloned. */
export function serializeResult(v: unknown): unknown {
  if (v instanceof Sheet) return { __sheet: v.id } satisfies SheetRef
  if (v instanceof Workbook) return undefined
  if (typeof v === 'function') return undefined
  return v
}
