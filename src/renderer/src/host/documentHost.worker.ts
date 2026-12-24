/**
 * DocumentHost worker entry: the authoritative workbook, engine and history live here.
 * See docs/PERFORMANCE_PLAN.md, "DocumentHost".
 */
import { setAutoHeights } from '@core/commands'
import { standInFonts } from '../fonts/standIn'
import { offscreenMeasure, textMeasure } from '../grid/measure'
import { forgetTextWidths } from '../grid/render'
import { serveWorkerRpc, type WorkerEndpoint } from '../workers/rpc'
import { HostCore } from './hostCore'
import type { HostReply, HostRequest } from './protocol'

// Rows follow their contents (core/commands/autoHeight.ts), measured here where the document is.
const canvas = offscreenMeasure()
if (canvas) {
  setAutoHeights(textMeasure(canvas))
  void standInFonts(forgetTextWidths)
}

const endpoint = globalThis as unknown as WorkerEndpoint
const core = new HostCore({ post: (message, transfer) => endpoint.postMessage(message, transfer) }, { inProcess: false })

serveWorkerRpc<HostRequest, HostReply>(endpoint, (request) => core.handle(request))
