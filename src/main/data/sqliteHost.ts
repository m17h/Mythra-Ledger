/**
 * Entry of the process that reads a SQLite database (built to out/main/sqliteHost.js): one request,
 * one answer. A process of its own, because a database from someone else can hold a view that never
 * finishes, and only ending the process stops that.
 */
import { DatabaseSync } from 'node:sqlite'

interface Request { path: string; table?: string; max?: number }
interface Port { on(event: 'message', cb: (m: { data: Request }) => void): void; postMessage(m: unknown): void }

function answer({ path, table, max = 0 }: Request): { ok: unknown } | { error: string } {
  let db: DatabaseSync | undefined
  try {
    db = new DatabaseSync(path, { readOnly: true, allowExtension: false })
    db.exec('PRAGMA trusted_schema=OFF; PRAGMA query_only=ON;')
    if (table === undefined) {
      const list = db.prepare("SELECT name, type FROM sqlite_schema WHERE type IN ('table','view') AND name NOT LIKE 'sqlite\\_%' ESCAPE '\\' ORDER BY name").all()
      return { ok: list.map((t) => ({ name: String(t.name), view: t.type === 'view' })) }
    }
    const st = db.prepare(`SELECT * FROM "${table.replace(/"/g, '""')}"`)
    st.setReadBigInts(true)
    const names = st.columns().map((c) => String(c.name)), rows: unknown[][] = []
    let more = false, size = 0
    for (const r of st.iterate() as Iterable<Record<string, unknown>>) {
      if (rows.length >= max || size > 400_000_000) { more = true; break }
      rows.push(names.map((n) => {
        const v = r[n]
        if (typeof v === 'bigint') return v >= -9007199254740991n && v <= 9007199254740991n ? Number(v) : String(v)
        if (typeof v === 'string') { size += v.length; return v }
        return typeof v === 'number' ? v : null
      }))
    }
    return { ok: { columns: names, rows, more } }
  } catch (e) { return { error: e instanceof Error ? e.message : String(e) } } finally { try { db?.close() } catch { /* nothing was open */ } }
}

const port = (process as unknown as { parentPort?: Port }).parentPort
if (port) port.on('message', ({ data }) => port.postMessage(answer(data)))
else process.on('message', (m) => process.send!(answer(m as Request))) // plain Node (tests)
