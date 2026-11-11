/**
 * Write a file atomically: data goes to a hidden temp sibling, which then replaces the target with
 * one rename. If anything fails, the previous file (if any) is untouched and the temp is removed.
 * Plain Node (no Electron) so it is unit-testable.
 */
import { rename, unlink, writeFile } from 'node:fs/promises'
import { basename, dirname, join } from 'node:path'
import { randomUUID } from 'node:crypto'

export async function writeFileAtomic(path: string, data: Uint8Array | string): Promise<void> {
  const temp = join(dirname(path), `.${basename(path)}.${randomUUID()}.tmp`)
  try {
    await writeFile(temp, data, { flag: 'wx' })
    await rename(temp, path)
  } finally {
    await unlink(temp).catch(() => {})
  }
}
