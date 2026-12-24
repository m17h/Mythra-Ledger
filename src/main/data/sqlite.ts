/**
 * Tables of a SQLite database, read with Node's own `node:sqlite` in a process that can be ended
 * (./sqliteHost.ts). Read-only, without extensions, and only whole tables and views: no SQL of the
 * document is ever run.
 */
import { utilityProcess } from 'electron'
import { join } from 'node:path'
import { DataError } from './web'

export interface DatabaseTable { name: string; view: boolean }
export interface DatabaseRows { columns: string[]; rows: unknown[][]; more: boolean }

export interface HostProcess { send(message: unknown): void; onMessage(cb: (m: unknown) => void): void; onExit(cb: () => void): void; kill(): void }
let start = (): HostProcess => {
  const p = utilityProcess.fork(join(import.meta.dirname, 'sqliteHost.js'), [], { serviceName: 'Mythra Ledger Database', stdio: 'ignore', execArgv: ['--no-warnings'] })
  return { send: (m) => p.postMessage(m), onMessage: (cb) => p.on('message', cb), onExit: (cb) => p.on('exit', cb), kill: () => p.kill() }
}
/** Tests run outside Electron. */
export function setHostForTest(fn: typeof start): void { start = fn }

function run<T>(data: { path: string; table?: string; max?: number }, timeoutMs: number, signal?: AbortSignal): Promise<T> {
  return new Promise((resolve, reject) => {
    if (signal?.aborted) return reject(new DataError('cancelled', 'Cancelled.'))
    const host = start()
    let done = false
    const stop = (e: DataError | null, value?: T) => {
      if (done) return
      done = true
      clearTimeout(timer)
      signal?.removeEventListener('abort', abort)
      host.kill()
      if (e) reject(e)
      else resolve(value as T)
    }
    const abort = () => stop(new DataError('cancelled', 'Cancelled.'))
    const timer = setTimeout(() => stop(new DataError('timeout', 'The database took too long to answer.')), timeoutMs)
    signal?.addEventListener('abort', abort)
    host.onMessage((reply) => {
      const m = reply as { ok?: T; error?: string }
      stop(m.error === undefined ? null : new DataError('failed', /not a database|malformed/i.test(m.error) ? 'This file is not a SQLite database, or it is damaged.' : `The database could not be read: ${m.error}`), m.ok)
    })
    host.onExit(() => stop(new DataError('failed', 'The database could not be read.')))
    host.send(data)
  })
}

export const databaseTables = (path: string, signal?: AbortSignal): Promise<DatabaseTable[]> => run({ path }, 15_000, signal)
export const databaseRows = (path: string, table: string, max = 1_048_575, signal?: AbortSignal): Promise<DatabaseRows> => run({ path, table, max }, 120_000, signal)
