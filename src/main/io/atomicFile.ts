/**
 * Write a file atomically and durably: data goes to a hidden temp sibling, which is flushed to
 * disk (fsync) and then replaces the target with one rename; the parent directory is fsynced too
 * where supported. Pre-rename failures preserve the previous file; a post-rename sync failure is
 * reported as an indeterminate durability outcome (the new file may already be visible).
 * fsync is NOT a macOS F_FULLFSYNC/storage-cache flush guarantee; see core/io/README.md.
 * Plain Node (no Electron) so it is unit-testable and usable from the io-host utility process.
 */
import { access, open, rename, stat, unlink } from 'node:fs/promises'
import { constants } from 'node:fs'
import { dirname, join } from 'node:path'
import { randomUUID } from 'node:crypto'

export type FileData = Uint8Array | string | Uint8Array[] | AsyncIterable<Uint8Array>

/** fsync a directory (makes a completed rename durable). Not supported on Windows: no-op there. */
export async function syncDir(dir: string): Promise<void> {
  if (process.platform === 'win32') return
  let fh: import('node:fs/promises').FileHandle | undefined
  try {
    fh = await open(dir, 'r')
    await fh.sync()
  } catch (error) {
    // Only known unsupported-operation errors are tolerable. EIO, ENOSPC, EACCES, etc. must
    // reach the caller: silently swallowing them would falsely acknowledge durable recovery.
    if (!['EINVAL', 'ENOTSUP', 'EOPNOTSUPP', 'ENOSYS'].includes((error as NodeJS.ErrnoException).code ?? '')) throw error
  } finally {
    await fh?.close()
  }
}

/** Write `data` (string, bytes or ordered chunks) to a new file and fsync it before closing. */
export async function writeAndSync(path: string, data: FileData, opts: { flag?: string; mode?: number } = {}): Promise<number> {
  const fh = await open(path, opts.flag ?? 'wx', opts.mode === undefined ? 0o666 : opts.mode & 0o7777)
  let bytes = 0
  try {
    const chunks = typeof data === 'string' ? [Buffer.from(data, 'utf8')] : data instanceof Uint8Array ? [data] : data
    let batch: Uint8Array[] = [], batchBytes = 0
    const flush = async () => {
      if (!batch.length) return
      const want = batchBytes
      const { bytesWritten } = await fh.writev(batch)
      bytes += bytesWritten
      if (bytesWritten < want) {
        let skip = bytesWritten
        for (const chunk of batch) {
          if (skip >= chunk.length) { skip -= chunk.length; continue }
          let at = skip
          skip = 0
          while (at < chunk.length) {
            const result = await fh.write(chunk, at, chunk.length - at)
            if (!result.bytesWritten) throw Object.assign(new Error('File write made no progress'), { code: 'EIO' })
            at += result.bytesWritten; bytes += result.bytesWritten
          }
        }
      }
      batch = []; batchBytes = 0
    }
    // Backpressure reaches XML rendering/deflate. Never collect the entire compressed file.
    for await (const chunk of chunks) {
      if (!chunk.length) continue
      batch.push(chunk); batchBytes += chunk.length
      if (batch.length >= 128 || batchBytes >= 4 * 1024 * 1024) await flush()
    }
    await flush()
    await fh.sync()
  } finally {
    await fh.close()
  }
  return bytes
}

export async function writeFileAtomic(path: string, data: FileData, opts: { mode?: number } = {}): Promise<void> {
  // Do not append to the basename: a valid 230-character target would exceed NAME_MAX.
  const temp = join(dirname(path), `.cellar-${randomUUID()}.tmp`)
  try {
    await writeAndSync(temp, data, { flag: 'wx', mode: opts.mode })
    await rename(temp, path)
    await syncDir(dirname(path))
  } finally {
    await unlink(temp).catch(() => {})
  }
}

/**
 * Durable atomic replace (temp + fsync + rename + directory fsync) that honours the destination's
 * permissions. Used by main and by the io-host, which writes only to paths main approved.
 */
export async function atomicWrite(path: string, data: FileData): Promise<void> {
  try {
    const existing = await stat(path).catch(error => { if (error.code === 'ENOENT') return null; throw error })
    // POSIX rename can replace a read-only file if its directory is writable.
    // Honor the destination's permissions instead, and preserve them on replacement.
    if (existing) {
      if (process.platform !== 'win32' && (existing.mode & 0o222) === 0) throw Object.assign(new Error('Read-only file'), { code: 'EACCES' })
      await access(path, constants.W_OK)
    }
    await writeFileAtomic(path, data, { mode: existing?.mode })
  } catch (error) {
    const code = (error as NodeJS.ErrnoException).code
    const detail = code === 'EACCES' || code === 'EPERM' || code === 'EROFS'
      ? 'The file or folder is read-only, permission was denied, or another application has locked the file. Close it in Excel or choose Save As to save elsewhere.'
      : code === 'EBUSY' ? 'The file is in use. Close it in Excel or another application and try again.'
      : code === 'ENOSPC' ? 'There is not enough free disk space.'
      : error instanceof Error ? error.message : String(error)
    throw new Error(`Could not save "${path}". ${detail}`, { cause: error })
  }
}
