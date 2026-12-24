/**
 * Calculates queries for the window: in a worker (./queryWorker.ts), or right here where there are no
 * workers (tests). It asks for sources by message and never touches a file or address itself.
 */
import { choices, combine, completeStep, firstSteps, isError, looksLikeHeaders, QueryError, QueryRunner, localeOf, readContent, settled, type Choice, type QueryColumn, type QueryDef, type QuerySource, type QueryTable, type Raw, type Step } from '@core/query'
import type { CellValue } from '@core/model/types'

export type Input = { raw: Raw } | { files: Raw[] } | { table: QueryTable }
export type Outside = Exclude<QuerySource, { kind: 'query' }>
export interface Preview { columns: QueryColumn[]; rows: CellValue[][]; /** All of them; `rows` can hold fewer. */ total: number; /** Rows with an error in them. */ errors: number }

type Job =
  | { op: 'run'; query: string; upto?: number; limit?: number; queries: QueryDef[] }
  /** What can be taken out of a file or web answer. */
  | { op: 'choices'; source: Outside }
  /** The source with what a new query says about it, and the steps it starts with. */
  | { op: 'first'; source: Outside; headers: boolean; locale?: string; /** The first row holds the headers; absent: as it looks. */ promote?: boolean }
  /** A new step with the columns it makes now. */
  | { op: 'complete'; query: string; upto: number; step: Step; queries: QueryDef[] }
  /** Different values of a column, for the filter list. */
  | { op: 'values'; query: string; upto?: number; column: string; queries: QueryDef[] }
export type ToServer = ({ t: 'job'; id: number } & Job) | { t: 'forget' } | { t: 'input'; id: number; ok?: Input; error?: string }
export type FromServer =
  | { t: 'done'; id: number; result: unknown }
  | { t: 'failed'; id: number; message: string; step?: number; query?: string }
  | { t: 'read'; id: number; source: Outside }
  | { t: 'step'; query: string; step: number; of: number }

export interface First { source: Outside; steps: Step[] }
export const MAX_VALUES = 1000

/** Answers messages; `post` sends one back. */
export function serveQueries(post: (m: FromServer) => void): (m: ToServer) => void {
  const waiting = new Map<number, { ok: (i: Input) => void; no: (e: Error) => void }>()
  let inputs = new Map<string, Promise<Input>>(), next = 1, turn: Promise<unknown> = Promise.resolve()
  // One file is read once, whatever is taken out of it.
  const read = (source: Outside): Promise<Input> => {
    const { content: _c, headers: _h, ...place } = source as Outside & { content?: unknown; headers?: unknown }
    const key = JSON.stringify(place)
    let p = inputs.get(key)
    if (!p) {
      const id = next++
      p = new Promise<Input>((ok, no) => { waiting.set(id, { ok, no }); post({ t: 'read', id, source }) })
      p.catch(() => inputs.delete(key))
      inputs.set(key, p)
    }
    return p
  }
  const runner = new QueryRunner([], read)
  let last = 0
  runner.onStep = (query, step, of) => { const now = Date.now(); if (now - last > 100) { last = now; post({ t: 'step', query, step, of }) } }

  const work = async (m: Job): Promise<unknown> => {
    switch (m.op) {
      case 'run': {
        runner.update(m.queries)
        const t = await runner.run(m.query, m.upto), errors = t.rows.reduce((n, r) => n + (r.some(isError) ? 1 : 0), 0)
        return { columns: t.columns, rows: m.limit !== undefined && t.rows.length > m.limit ? t.rows.slice(0, m.limit) : t.rows, total: t.rows.length, errors } satisfies Preview
      }
      case 'choices': {
        const i = await read(m.source)
        if ('files' in i) { if (!i.files.length) throw new QueryError('The folder has no files that fit.'); return choices(i.files[0]) }
        return 'raw' in i ? choices(i.raw) : [] satisfies Choice[]
      }
      case 'first': {
        const i = await read(m.source), { source } = m
        if ('table' in i) return { source, steps: firstSteps(i.table, m.headers, m.locale, m.promote) } satisfies First
        if (!('content' in source)) return { source, steps: [] } satisfies First
        const raw = 'raw' in i ? i.raw : i.files[0]
        if (!raw) throw new QueryError('The folder has no files that fit.')
        const content = settled(raw, source.content), t = await readContent(raw, content)
        if (source.kind !== 'folder' || !('files' in i)) return { source: { ...source, content }, steps: firstSteps(t, m.headers, m.locale, m.promote) } satisfies First
        const next = { ...source, content, ...(!m.headers && (m.promote ?? looksLikeHeaders(t, m.locale)) ? { headers: true } : {}) }
        return { source: next, steps: firstSteps(await combine(i.files, next), true, m.locale) } satisfies First
      }
      case 'complete': {
        runner.update(m.queries)
        const t = await runner.run(m.query, m.upto), other = m.step.op === 'join' ? await runner.run(m.step.query) : null, q = m.queries.find((x) => x.id === m.query)
        return completeStep(t, m.step, { locale: q && localeOf(q), query: () => other! })
      }
      case 'values': {
        runner.update(m.queries)
        const t = await runner.run(m.query, m.upto), i = t.columns.findIndex((c) => c.name === m.column), seen = new Set<CellValue>()
        for (const r of t.rows) { if (!isError(r[i])) seen.add(r[i] ?? null); if (seen.size > MAX_VALUES) break }
        return { values: [...seen].slice(0, MAX_VALUES), more: seen.size > MAX_VALUES }
      }
    }
  }
  return (m) => {
    if (m.t === 'input') {
      const w = waiting.get(m.id)
      waiting.delete(m.id)
      if (m.ok) w?.ok(m.ok)
      else w?.no(new QueryError(m.error ?? 'The source could not be read.'))
    } else if (m.t === 'forget') { turn = turn.then(() => { inputs = new Map(); runner.forget() }) } else {
      // One after the other: they share the runner and what it keeps.
      const job = turn.then(() => work(m))
      turn = job.catch(() => undefined)
      job.then((result) => post({ t: 'done', id: m.id, result }), (e: unknown) => post({ t: 'failed', id: m.id, message: e instanceof Error ? e.message : String(e), ...(e instanceof QueryError ? { step: e.step, query: e.query } : {}) }))
    }
  }
}
