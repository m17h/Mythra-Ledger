/**
 * What the user allowed each document to read. Kept per window while the document is open, and
 * remembered for files (as Excel's trusted documents): by path and creation time, so that another
 * file that later takes the same name starts without any of it.
 */
import { readFile, stat } from 'node:fs/promises'
import { atomicWrite } from '../io/atomicFile'
import { covered, parseSource, webHost } from '../../shared/dataSources'

interface Remembered { path: string; created: number; sources: string[] }
const MAX_FILES = 300, MAX_SOURCES = 200

const samePath = (a: string, b: string) => (process.platform === 'linux' ? a === b : a.toLowerCase() === b.toLowerCase())
const valid = (s: unknown): s is string => typeof s === 'string' && s.length < 4096 && parseSource(s) !== null

export class Grants {
  private open = new Map<number, { doc: string; sources: Set<string> }>()
  private known: Remembered[] | null = null
  private writing: Promise<void> = Promise.resolve()

  constructor(private file: () => string, private created: (path: string) => Promise<number | null> = async (p) => { try { return Math.floor((await stat(p)).birthtimeMs) } catch { return null } }) {}

  private async load(): Promise<Remembered[]> {
    if (this.known) return this.known
    let list: Remembered[] = []
    try {
      const data: unknown = JSON.parse(await readFile(this.file(), 'utf8'))
      if (Array.isArray(data)) list = data.filter((x): x is Remembered => typeof x?.path === 'string' && typeof x.created === 'number' && Array.isArray(x.sources)).map((x) => ({ path: x.path, created: x.created, sources: x.sources.filter(valid).slice(0, MAX_SOURCES) }))
    } catch { /* nothing yet, or damaged: ask again */ }
    return (this.known ??= list)
  }

  /** A window shows another document: what the user allowed it before, if it is a file seen earlier. */
  async document(windowId: number, doc: string, path: string | null): Promise<string[]> {
    const entry = { doc, sources: new Set<string>() }
    this.open.set(windowId, entry)
    if (path) {
      const hit = (await this.load()).find((r) => samePath(r.path, path))
      if (hit && hit.created === await this.created(path)) for (const s of hit.sources) entry.sources.add(s)
    }
    return [...entry.sources]
  }

  /** The user allowed these. With a path they are remembered for that file. */
  async allow(windowId: number, doc: string, path: string | null, sources: unknown): Promise<void> {
    const entry = this.open.get(windowId)
    if (!entry || entry.doc !== doc || !Array.isArray(sources)) throw new Error('This document is no longer open.')
    for (const s of sources.slice(0, MAX_SOURCES)) if (valid(s)) entry.sources.add(s)
    if (path) await this.remember(path, [...entry.sources])
  }

  private async remember(path: string, sources: string[]): Promise<void> {
    const list = await this.load(), created = await this.created(path)
    const rest = list.filter((r) => !samePath(r.path, path))
    this.known = created === null || !sources.length ? rest : [{ path, created, sources: sources.slice(0, MAX_SOURCES) }, ...rest].slice(0, MAX_FILES)
    const text = JSON.stringify(this.known)
    this.writing = this.writing.then(() => atomicWrite(this.file(), text)).catch((e) => console.error('Could not remember what this document may read:', e))
    await this.writing
  }

  /** Forget every file. */
  async clear(): Promise<void> {
    this.known = []
    this.writing = this.writing.then(() => atomicWrite(this.file(), '[]')).catch(() => {})
    await this.writing
  }

  has(windowId: number, source: string): boolean { return covered(this.open.get(windowId)?.sources ?? [], source) }
  web(windowId: number, url: string): 'no' | 'web' | 'local' {
    const host = webHost(url)
    if (!host) return 'no'
    return this.has(windowId, `local:${host}`) ? 'local' : this.has(windowId, `web:${host}`) ? 'web' : 'no'
  }
  close(windowId: number): void { this.open.delete(windowId) }
}
