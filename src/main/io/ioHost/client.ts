/**
 * Main-process side of the io-host utility process: spawns it lazily, forwards path-approved
 * save requests, and reports crashes so callers fall back. If the utility process cannot run at
 * all, saves run in-process (same code, plain Node, off the renderer thread anyway).
 */
import { app, BrowserWindow, MessageChannelMain, utilityProcess, type UtilityProcess } from 'electron'
import { randomUUID } from 'node:crypto'
import { join } from 'node:path'
import { availableParallelism } from 'node:os'
import { HostState, runHostSave, type HostSaveRequest, type HostSaveResult } from './hostCore'
import { MissingBlocksError } from '../../../core/io/save/assemble'
import type { HostToMain, MainToHost } from './protocol'
import { PortSaveWaiters, type PortSaveKind } from './portWaiters'

/** How long an approval stays valid in the io-host (PortSessions default) and main's margin. */
const APPROVAL_TTL_MS = 120_000
const waiters = new PortSaveWaiters(() => {
  console.warn('[io-host] running save stopped responding; terminating the writer before releasing its staging files')
  child?.kill()
})

export class IoHostError extends Error {
  constructor(message: string, readonly code: 'crashed' | 'missing' | 'failed', readonly missing?: string[]) { super(message) }
}

let child: UtilityProcess | null = null
let ready: Promise<UtilityProcess | null> | null = null
let nextId = 1
const pending = new Map<number, { resolve: (r: HostSaveResult) => void; reject: (e: Error) => void }>()
let inProcess: HostState | null = null
let disabled = false
/** Saves running over a renderer's direct port (main only sees start/end). */
let portBusy = 0
const portOwners = new Map<string, number>()
let portSaved: (path: string, windowId: number | undefined, sha256: string | undefined, notice: string | undefined) => void = () => {}
/** Called after a successful save over a direct port (recent files etc.). */
export function onPortSaved(fn: typeof portSaved): void { portSaved = fn }

function spawn(): Promise<UtilityProcess | null> {
  if (disabled) return Promise.resolve(null)
  if (ready) return ready
  ready = new Promise(resolve => {
    let proc: UtilityProcess
    try {
      proc = utilityProcess.fork(join(import.meta.dirname, 'ioHost.js'), [], { serviceName: 'Mythra Ledger IO', stdio: 'inherit', env: { ...process.env, UV_THREADPOOL_SIZE: String(Math.max(4, Math.min(16, availableParallelism()))) } })
    } catch (error) {
      console.error('Could not start the io-host; saving in the main process', error)
      disabled = true
      resolve(null)
      return
    }
    const timer = setTimeout(() => { console.error('io-host did not start; saving in the main process'); disabled = true; proc.kill(); resolve(null) }, 10_000)
    proc.on('message', (m: HostToMain) => {
      if (m?.type === 'ready') { clearTimeout(timer); child = proc; resolve(proc); return }
      if (m?.type === 'portSave') {
        if (m.phase === 'start') { waiters.settle(m); portBusy++; return }
        const windowId = m.token ? portOwners.get(m.token) : undefined
        if (m.token) portOwners.delete(m.token)
        const kind = waiters.settle(m)
        if (m.phase !== 'end') return
        portBusy = Math.max(0, portBusy - 1)
        // AutoRecover snapshots are finalised by their waiter, never recorded as recent files.
        if (m.ok && m.path && kind !== 'snapshot') portSaved(m.path, windowId, m.sha256, m.notice)
        return
      }
      if (m?.type !== 'saved' && m?.type !== 'failed') return
      const p = pending.get(m.id)
      if (!p) return
      pending.delete(m.id)
      if (m.type === 'saved') p.resolve(m.result)
      else p.reject(new IoHostError(m.message, m.missing ? 'missing' : 'failed', m.missing))
    })
    proc.on('exit', code => {
      clearTimeout(timer)
      child = null
      ready = null
      portBusy = 0
      portOwners.clear()
      waiters.failAll(`The background saver stopped (exit ${code}).`)
      // Renderers drop their direct ports and fall back (or reconnect on the next save).
      for (const w of BrowserWindow.getAllWindows()) if (!w.webContents.isDestroyed()) w.webContents.send('io:host-exit')
      for (const [id, p] of pending) { pending.delete(id); p.reject(new IoHostError(`The background saver stopped (exit ${code}).`, 'crashed')) }
      resolve(null)
    })
  })
  return ready
}

/** Save through the io-host. `request.path` MUST already be approved by the caller. */
export async function hostSave(request: HostSaveRequest): Promise<HostSaveResult> {
  const proc = await spawn()
  if (!proc) {
    inProcess ??= new HostState()
    try { return await runHostSave(request, inProcess) } catch (e) {
      if (e instanceof MissingBlocksError) throw new IoHostError(e.message, 'missing', e.keys)
      throw e
    }
  }
  const id = nextId++
  return new Promise((resolve, reject) => {
    pending.set(id, { resolve, reject })
    proc.postMessage({ type: 'save', id, request } satisfies MainToHost)
  })
}

/**
 * Give a window a direct MessagePort to the io-host: save data (encoded blocks, transferred)
 * then goes renderer -> io-host without passing through main's JavaScript. Main still approves
 * every destination (approvePortSave) and the io-host validates every message.
 */
export async function connectWindowPort(win: BrowserWindow): Promise<boolean> {
  const proc = await spawn()
  if (!proc || win.isDestroyed()) return false
  const { port1, port2 } = new MessageChannelMain()
  proc.postMessage({ type: 'port', windowId: win.id } satisfies MainToHost, [port2])
  win.webContents.postMessage('io:port', null, [port1])
  return true
}

/** One-time approval for a direct-port save of `windowId` to `path` (already validated). `settled`: whether it was written. */
export async function approvePortSave(windowId: number, path: string, encrypt?: string, settled?: (written: boolean) => void): Promise<string | null> {
  const approved = await approvePortWrite(windowId, path, 'file', encrypt)
  if (!approved) return null
  if (settled) approved.done.then(() => settled(true), () => settled(false))
  return approved.token
}

/**
 * Approval plus a promise that settles when the io-host reports that save (resolves with the
 * written path; rejects with a PortSaveError when it failed, was refused, or never came).
 */
export async function approvePortWrite(windowId: number, path: string, kind: PortSaveKind, encrypt?: string): Promise<{ token: string; done: Promise<string> } | null> {
  const proc = await spawn()
  if (!proc) return null
  const token = randomUUID()
  const done = waiters.register(token, kind, APPROVAL_TTL_MS + 10_000)
  portOwners.set(token, windowId)
  void done.finally(() => portOwners.delete(token)).catch(() => {})
  proc.postMessage({ type: 'approve', token, path, windowId, encrypt } satisfies MainToHost)
  return { token, done }
}

export function dropDocument(docId: string): void {
  child?.postMessage({ type: 'drop', docId } satisfies MainToHost)
  inProcess?.cache.drop(docId)
  inProcess?.zipCache.dropPrefix(docId + ':')
}

export const hostBusy = () => pending.size > 0 || portBusy > 0
export async function drainHost(): Promise<void> {
  while (hostBusy()) await new Promise(r => setTimeout(r, 25))
}

/** Quit waits for background saves still writing (never cut a save in half). */
export function registerIoHostLifecycle(): void {
  if (typeof app?.on !== "function") return // unit tests with a partial electron mock
  let draining = false
  app.on('will-quit', event => {
    if (!draining && hostBusy()) {
      event.preventDefault()
      draining = true
      void drainHost().finally(() => app.quit())
      return
    }
    child?.kill()
  })
}
