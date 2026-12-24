/** Runs queries for the window: a session keeps the sources it has read, so that previews are quick. */
import * as core from '@core/commands'
import { countText } from '@core/format'
import { fits, QueryError, type Choice, type QueryDef, type QuerySource, type Raw, type Step } from '@core/query'
import type { CellValue } from '@core/model/types'
import type { Workbook } from '@core/model/workbook'
import { fileSource, folderSource, webHost, webSource } from '../../../shared/dataSources'
import { unlock } from '../files/lock'
import { docCall } from '../host/route'
import { createWorker } from '../workers/isolation'
import { dataApi, may, want } from './access'
import { serveQueries, type First, type FromServer, type Input, type Outside, type Preview, type ToServer } from './queryServe'
import { got, ReadError } from './readBook'

export class Cancelled extends Error { constructor() { super('Cancelled.') } }

/** What a source reads outside the workbook, for the user to allow; null when it stays inside. */
export function outside(s: QuerySource): string | null {
  switch (s.kind) {
    case 'file': case 'sqlite': return fileSource(s.path)
    case 'folder': return folderSource(s.path)
    case 'web': return webSource(s.url)
    default: return null
  }
}
/** Everything a query reads, also through the queries it uses. */
export function outsideOf(queries: readonly QueryDef[], ids: string[]): string[] {
  const out = new Set<string>(), seen = new Set<string>(), todo = [...ids]
  while (todo.length) {
    const id = todo.pop()!, q = queries.find((x) => x.id === id)
    if (!q || seen.has(id)) continue
    seen.add(id)
    const s = q.excel?.why ? null : outside(q.source)
    if (s) out.add(s)
    if (q.source.kind === 'query') todo.push(q.source.id)
    for (const x of q.steps) if (x.op === 'append') todo.push(...x.queries); else if (x.op === 'join') todo.push(x.query)
  }
  return [...out]
}

const MAX_WEB = 200 * 1024 * 1024
const MAX_FILES = 2000
const nameOf = (path: string): string => path.split(/[\\/]/).pop() ?? path

async function open(raw: Raw): Promise<Raw> {
  // Protected workbooks ask for their password here; the worker only sees the open file.
  const file = await unlock(raw.bytes, raw.name)
  if (!file) throw new Cancelled()
  if (file.lock) window.api?.security?.release?.(file.lock)
  return { ...raw, bytes: file.bytes }
}

/** The data of a source. The main process refuses what the document may not read. */
export async function readSource(wb: Workbook, source: Outside, id: string): Promise<Input> {
  switch (source.kind) {
    case 'file': return { raw: await open({ bytes: (await got(dataApi()?.file(id, source.path))).bytes, name: nameOf(source.path) }) }
    case 'web': {
      const r = await got(dataApi()?.web(id, source.url, { maxBytes: MAX_WEB, timeoutMs: 120_000 })).catch((e: unknown) => {
        // A server on the user's own network needs a permission of its own; the message bar asks for it.
        const host = e instanceof ReadError && e.failure === 'local' ? webHost(source.url) : null
        if (host) want(wb, [`local:${host}`])
        throw e
      })
      return { raw: await open({ bytes: r.bytes, name: nameOf(new URL(r.url).pathname), type: r.type }) }
    }
    case 'folder': {
      const { files } = await got(dataApi()?.folder(id, source.path))
      const top = source.path.replace(/[\\/]+$/, '').toLowerCase()
      const mine = files.filter((f) => fits(f.name, source.pattern) && !/^(?:~\$|\.)/.test(f.name) && (source.deep || f.folder.replace(/[\\/]+$/, '').toLowerCase() === top)).sort((a, b) => a.path.localeCompare(b.path, 'en', { numeric: true }))
      if (mine.length > MAX_FILES) throw new QueryError(`The folder has ${countText(mine.length)} files that fit. Up to ${countText(MAX_FILES)} can be combined.`)
      const out: Raw[] = []
      for (const f of mine) out.push(await open({ bytes: (await got(dataApi()?.file(id, f.path))).bytes, name: f.name }))
      return { files: out }
    }
    case 'sqlite': {
      const r = await got(dataApi()?.sqliteRows(id, source.path, source.table))
      if (r.more) throw new QueryError('The table has more rows than a sheet can hold.')
      return { table: { columns: r.columns.map((name) => ({ name, type: 'any' })), rows: r.rows as CellValue[][] } }
    }
    case 'workbook': return { table: await docCall(wb, 'cmd', 'queryRange', core.queryRange, [source.ref], true) }
  }
}

type Job = Extract<ToServer, { t: 'job' }> extends infer J ? (J extends unknown ? Omit<J, 't' | 'id'> : never) : never

export class QuerySession {
  private send: (m: ToServer) => void
  private worker: Worker | null = null
  private jobs = new Map<number, { ok: (v: never) => void; no: (e: Error) => void }>()
  private next = 1
  private reads = new Set<string>()
  private closed = false
  get stopped(): boolean { return this.closed }
  onStep: ((query: string, step: number, of: number) => void) | null = null

  constructor(private wb: Workbook) { this.send = this.start() }

  private start(): (m: ToServer) => void {
    const take = (m: FromServer) => this.take(m)
    if (typeof Worker === 'undefined') { const serve = serveQueries((m) => queueMicrotask(() => take(m))); return serve }
    const w = createWorker(() => new Worker(new URL('./queryWorker.ts', import.meta.url), { type: 'module' }))
    w.onmessage = (e: MessageEvent<FromServer>) => take(e.data)
    w.onerror = (e) => { e.preventDefault(); this.fail(new QueryError('The query stopped unexpectedly, probably for lack of memory. Take fewer rows or columns.')) }
    this.worker = w
    return (m) => w.postMessage(m)
  }
  private fail(e: Error): void { for (const j of this.jobs.values()) j.no(e); this.jobs.clear() }

  private take(m: FromServer): void {
    if (this.closed) return
    if (m.t === 'step') return this.onStep?.(m.query, m.step, m.of)
    if (m.t === 'read') {
      const id = crypto.randomUUID()
      this.reads.add(id)
      void readSource(this.wb, m.source, id).then((ok) => this.reply({ t: 'input', id: m.id, ok }), (e: unknown) => {
        if (e instanceof Cancelled) this.close()
        else this.reply({ t: 'input', id: m.id, error: e instanceof Error ? e.message : String(e) })
      }).finally(() => this.reads.delete(id))
      return
    }
    const j = this.jobs.get(m.id)
    this.jobs.delete(m.id)
    if (m.t === 'done') j?.ok(m.result as never)
    else j?.no(new QueryError(m.message, m.step, m.query))
  }
  private reply(m: ToServer): void { if (!this.closed) this.send(m) }
  private job<T>(j: Job): Promise<T> {
    if (this.closed) return Promise.reject(new Cancelled())
    const id = this.next++
    return new Promise<T>((ok, no) => { this.jobs.set(id, { ok, no }); this.send({ t: 'job', id, ...j } as ToServer) })
  }

  /** The result after `upto` steps; `limit` rows of it. */
  run(queries: QueryDef[], query: string, o: { upto?: number; limit?: number } = {}): Promise<Preview> { return this.job({ op: 'run', queries, query, ...o }) }
  choices(source: Outside): Promise<Choice[]> { return this.job({ op: 'choices', source }) }
  /** The source as a new query has it, and its first steps. */
  first(source: Outside, headers: boolean, locale?: string, promote?: boolean): Promise<First> { return this.job({ op: 'first', source, headers, locale, promote }) }
  complete(queries: QueryDef[], query: string, upto: number, step: Step): Promise<Step> { return this.job({ op: 'complete', queries, query, upto, step }) }
  values(queries: QueryDef[], query: string, upto: number, column: string): Promise<{ values: CellValue[]; more: boolean }> { return this.job({ op: 'values', queries, query, upto, column }) }
  /** Read the sources again next time. */
  forget(): void { if (!this.closed) this.send({ t: 'forget' }) }
  /** Stop everything; what is waited for ends with Cancelled. */
  close(): void {
    if (this.closed) return
    this.closed = true
    for (const id of this.reads) dataApi()?.cancel(id)
    this.worker?.terminate()
    this.fail(new Cancelled())
  }
}
export const allowedAll = (wb: Workbook, sources: string[]): boolean => sources.every((s) => may(wb, s))
