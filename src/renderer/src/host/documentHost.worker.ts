/**
 * DocumentHost worker entry: the authoritative workbook, engine and history live here.
 * See docs/PERFORMANCE_PLAN.md, "DocumentHost".
 */
import { serveWorkerRpc, type WorkerEndpoint } from '../workers/rpc'
import { HostCore } from './hostCore'
import type { HostReply, HostRequest } from './protocol'

const endpoint = globalThis as unknown as WorkerEndpoint
const core = new HostCore({ post: (message, transfer) => endpoint.postMessage(message, transfer) }, { inProcess: false })

serveWorkerRpc<HostRequest, HostReply>(endpoint, (request) => core.handle(request))
