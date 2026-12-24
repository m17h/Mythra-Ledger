/** Calculates queries: gets the sources (through whoever calls it), then goes through the steps. */
import type { CellValue } from '../model/types'
import { readContent, type Raw } from './sources'
import { applyStep, freeName } from './steps'
import { QueryError, type QueryDef, type QuerySource, type QueryTable } from './types'

/** Gives a source's data. Files and web answers as bytes, databases and ranges of the workbook as a table. */
export type SourceReader = (source: Exclude<QuerySource, { kind: 'query' }>, query: QueryDef) => Promise<{ raw: Raw } | { files: Raw[] } | { table: QueryTable }>

/** Does a file name fit "*.csv"? Several patterns are separated by semicolons. */
export function fits(name: string, pattern: string | undefined): boolean {
  if (!pattern?.trim()) return true
  return pattern.split(';').some((p) => new RegExp(`^${p.trim().replace(/[.+^${}()|[\]\\]/g, '\\$&').replace(/\*/g, '.*').replace(/\?/g, '.')}$`, 'i').test(name))
}

/** Results kept for the preview: this many, and no more cells than this in all of them (beyond the newest). */
const KEPT = 60, KEPT_CELLS = 20_000_000
const cells = (t: QueryTable): number => t.rows.length * t.columns.length

export class QueryRunner {
  /** Results of earlier steps, by what led to them, so that a change of the last step does not start over. */
  private memo = new Map<string, QueryTable>()
  private inputs = new Map<string, Promise<QueryTable>>()
  private busy = new Set<string>()
  onStep: ((query: string, step: number, of: number) => void) | null = null

  constructor(private queries: QueryDef[], private read: SourceReader) {}

  /** New definitions; sources already read are kept. */
  update(queries: QueryDef[]): void { this.queries = queries }
  /** Read the sources again next time. */
  forget(): void { this.inputs.clear(); this.memo.clear() }

  /** The result after `upto` steps (all of them when absent; 0: the source). */
  async run(id: string, upto?: number): Promise<QueryTable> { return (await this.result(id, upto)).table }

  private async result(id: string, upto?: number): Promise<{ key: string; table: QueryTable }> {
    const q = this.queries.find((x) => x.id === id)
    if (!q) throw new QueryError('A query this one uses no longer exists.')
    if (q.excel?.why) throw new QueryError(`“${q.name}” was made in Excel with steps that cannot be calculated here: ${q.excel.why}`, undefined, q.id)
    if (this.busy.has(id)) throw new QueryError(`“${q.name}” uses its own result.`, undefined, q.id)
    this.busy.add(id)
    let step = -1
    try {
      let { key, table } = await this.source(q)
      const steps = q.steps.slice(0, upto)
      for (step = 0; step < steps.length; step++) {
        const s = steps[step], others = new Map<string, QueryTable>()
        let more = ''
        for (const other of s.op === 'append' ? s.queries : s.op === 'join' ? [s.query] : []) { const r = await this.result(other); others.set(other, r.table); more += `|${r.key}` }
        const { label: _label, ...body } = s
        key = `${key}\n${JSON.stringify(body)}${more}`
        const known = this.memo.get(key)
        this.onStep?.(id, step, steps.length)
        table = known ?? applyStep(table, s, { locale: localeOf(q), query: (x) => others.get(x)! })
        this.memo.delete(key)
        this.memo.set(key, table)
        let total = 0
        for (const x of this.memo.values()) total += cells(x)
        for (const [k, x] of this.memo) { if (this.memo.size <= KEPT && (total <= KEPT_CELLS || k === key)) break; total -= cells(x); this.memo.delete(k) }
      }
      return { key, table }
    } catch (e) {
      if (e instanceof QueryError) { e.step ??= step; e.query ??= q.id; throw e }
      throw new QueryError(e instanceof Error ? e.message : String(e), step, q.id)
    } finally { this.busy.delete(id) }
  }

  private async source(q: QueryDef): Promise<{ key: string; table: QueryTable }> {
    const s = q.source
    if (s.kind === 'query') return this.result(s.id)
    const key = JSON.stringify(s)
    let input = this.inputs.get(key)
    if (!input) {
      input = this.load(s, q)
      this.inputs.set(key, input)
      input.catch(() => this.inputs.delete(key))
    }
    return { key, table: await input }
  }

  private async load(s: Exclude<QuerySource, { kind: 'query' }>, q: QueryDef): Promise<QueryTable> {
    const got = await this.read(s, q)
    if ('table' in got) return got.table
    if ('raw' in got) return readContent(got.raw, (s as { content: Parameters<typeof readContent>[1] }).content)
    if (s.kind !== 'folder') throw new QueryError('The source could not be read.')
    return combine(got.files, s)
  }
}

/** How numbers and dates are written in this query: as its first Change Type step says. */
export function localeOf(q: QueryDef): string | undefined {
  for (const s of q.steps) if (s.op === 'types' && s.locale) return s.locale
  return undefined
}

/** The files of a folder below each other, with the name of the file in front. */
export async function combine(files: Raw[], s: Extract<QuerySource, { kind: 'folder' }>): Promise<QueryTable> {
  if (!files.length) throw new QueryError('The folder has no files that fit.')
  const all: QueryTable[] = []
  for (const f of files) {
    let t: QueryTable
    try {
      t = await readContent(f, s.content)
      if (s.headers) t = applyStep(t, { op: 'headers' }, { query: () => { throw new Error() } })
    } catch (e) { throw new QueryError(`${f.name}: ${e instanceof Error ? e.message : String(e)}`) }
    const name = freeName(t.columns.map((c) => c.name), 'Source.Name')
    all.push({ columns: [{ name, type: 'text' }, ...t.columns], rows: t.rows.map((r): CellValue[] => [f.name, ...r]) })
  }
  // Columns are matched by name; one that is new in a later file is added at the end.
  return all.length === 1 ? all[0] : applyStep(all[0], { op: 'append', queries: all.slice(1).map((_, i) => String(i + 1)) }, { query: (i) => all[Number(i)] })
}
