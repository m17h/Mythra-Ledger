/**
 * What a document may read outside itself, as one text per source:
 *   file:C:\data\prices.xlsx    folder:C:\data\months    web:api.example.com    local:printer.lan:8080
 * "local" is a web address on this computer or the local network; it is asked for separately, as such
 * addresses reach things the internet cannot. The user grants sources one document at a time.
 */
export type SourceKind = 'file' | 'folder' | 'web' | 'local'
export interface Source { kind: SourceKind; where: string }

const norm = (path: string): string => (/^[a-z]:|^[\\/]{2}/i.test(path) ? path.replace(/\//g, '\\').toLowerCase() : path)

export const fileSource = (path: string): string => `file:${path}`
export const folderSource = (path: string): string => `folder:${path.replace(/[\\/]+$/, '')}`
export function parseSource(text: string): Source | null {
  const m = /^(file|folder|web|local):(.+)$/s.exec(text)
  return m ? { kind: m[1] as SourceKind, where: m[2] } : null
}

/** The host of a web address (with a port that is not the usual one), or null when it cannot be used. */
export function webHost(url: string): string | null {
  try {
    const u = new URL(url)
    return (u.protocol === 'http:' || u.protocol === 'https:') && u.hostname ? u.host.toLowerCase() : null
  } catch { return null }
}
export const webSource = (url: string): string | null => { const h = webHost(url); return h && `web:${h}` }

const key = (text: string): string => { const s = parseSource(text); return s ? `${s.kind}:${s.kind === 'file' || s.kind === 'folder' ? norm(s.where) : s.where.toLowerCase()}` : text }

/** Is `want` covered by what was granted? A folder covers the files directly in and below it, "local" covers "web". */
export function covered(granted: Iterable<string>, want: string): boolean {
  const k = key(want), s = parseSource(want)
  if (!s) return false
  for (const g of granted) {
    const have = key(g)
    if (have === k) return true
    if (s.kind === 'web' && have === `local:${s.where.toLowerCase()}`) return true
    if ((s.kind === 'file' || s.kind === 'folder') && have.startsWith('folder:')) {
      const dir = have.slice(7), path = norm(s.where)
      if ((path.startsWith(dir + '\\') || path.startsWith(dir + '/')) && !/(?:^|[\\/])\.\.(?:[\\/]|$)/.test(path)) return true
    }
  }
  return false
}

/** As people read it in the message bar. */
export function sourceText(text: string): string {
  const s = parseSource(text)
  if (!s) return text
  if (s.kind === 'local') return `${s.where} (on this computer or your network)`
  if (/^[\\/]{2}/.test(s.where)) return `${s.where} (on another computer)`
  return s.where
}

export type DataFailure = 'refused' | 'local' | 'offline' | 'status' | 'tooBig' | 'timeout' | 'cancelled' | 'missing' | 'failed'
export interface WebReply { url: string; status: number; type: string; bytes: Uint8Array }
export interface FileReply { path: string; bytes: Uint8Array; modified: number }
export interface FolderEntry { path: string; name: string; folder: string; size: number; modified: number; created: number }
export type Reply<T> = { ok: T } | { failure: DataFailure; message: string }
