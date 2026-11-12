/** Main-owned content identity of the bytes opened/successfully saved by each window. */
import { createHash } from 'node:crypto'
import { resolve } from 'node:path'

export function contentHash(data: Uint8Array | Uint8Array[]): string {
  const hash = createHash('sha256')
  for (const chunk of Array.isArray(data) ? data : [data]) hash.update(chunk)
  return hash.digest('hex')
}
export class OpenedFiles {
  private entries = new Map<number, { path: string; digest: string }>()
  record(windowId: number, path: string, digest: string): void {
    if (!/^[0-9a-f]{64}$/.test(digest)) { this.forget(windowId); return }
    this.entries.delete(windowId)
    this.entries.set(windowId, { path: resolve(path), digest })
    // Defensive bound even if a window's close notification was lost.
    if (this.entries.size > 1024) this.entries.delete(this.entries.keys().next().value!)
  }
  digest(windowId: number, path: string): string | undefined {
    const entry = this.entries.get(windowId)
    return entry?.path === resolve(path) ? entry.digest : undefined
  }
  forget(windowId: number): void { this.entries.delete(windowId) }
}
export const openedFiles = new OpenedFiles()
