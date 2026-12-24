/** Files and folders a document reads: linked workbooks and the sources of queries. */
import { open, readdir, stat } from 'node:fs/promises'
import { isAbsolute, join, resolve, sep } from 'node:path'
import type { FileReply, FolderEntry } from '../../shared/dataSources'
import { DATABASE, isOpenable, TEXT_SOURCE } from '../../shared/fileTypes'
import { DataError } from './web'

export const MAX_FILE_BYTES = 512 * 1024 * 1024
const MAX_ENTRIES = 5000, MAX_DEPTH = 12

/** An absolute path of a type that holds data, or an error. */
export function dataPath(path: unknown): string {
  if (typeof path !== 'string' || !isAbsolute(path) || path.includes('\0') || path.length > 4096) throw new DataError('refused', 'The location of the file is not known.')
  if (!isOpenable(path) && !TEXT_SOURCE.test(path) && !DATABASE.test(path)) throw new DataError('refused', 'This type of file cannot be read.')
  return resolve(path)
}

const problem = (path: string, e: unknown): DataError => {
  if (e instanceof DataError) return e
  const code = (e as NodeJS.ErrnoException)?.code ?? ''
  if (code === 'ENOENT' || code === 'ENOTDIR') return new DataError('missing', `“${path}” was not found.`)
  if (code === 'EBUSY' || code === 'EPERM' || code === 'EACCES') return new DataError('failed', `“${path}” cannot be read now. It may be open in another program, or you may not have permission.`)
  return new DataError('failed', `“${path}” could not be read${code ? ` (${code})` : ''}.`)
}

export async function readData(path: string, signal?: AbortSignal, max = MAX_FILE_BYTES): Promise<FileReply> {
  let fh: Awaited<ReturnType<typeof open>> | undefined
  try {
    fh = await open(path, 'r')
    const info = await fh.stat()
    if (!info.isFile()) throw new DataError('missing', `“${path}” is not a file.`)
    if (info.size > max) throw new DataError('tooBig', `“${path}” is too big to read (${Math.round(info.size / 1024 / 1024)} MB).`)
    const bytes = await fh.readFile({ signal })
    return { path, bytes: new Uint8Array(bytes.buffer, bytes.byteOffset, bytes.byteLength), modified: info.mtimeMs }
  } catch (e) {
    if (signal?.aborted) throw new DataError('cancelled', 'Cancelled.')
    throw problem(path, e)
  } finally { await fh?.close() }
}

/** The files in a folder and the folders below it, by name. Links are not followed. */
export async function listFolder(path: unknown, signal?: AbortSignal): Promise<{ files: FolderEntry[]; more: boolean }> {
  if (typeof path !== 'string' || !isAbsolute(path) || path.includes('\0') || path.length > 4096) throw new DataError('refused', 'The location of the folder is not known.')
  const root = resolve(path), files: FolderEntry[] = []
  let more = false
  const visit = async (dir: string, depth: number): Promise<void> => {
    let list
    try { list = await readdir(dir, { withFileTypes: true }) } catch (e) { if (depth) return; throw problem(dir, e) }
    list.sort((a, b) => a.name.localeCompare(b.name, 'en', { numeric: true }))
    for (const e of list) {
      if (signal?.aborted) throw new DataError('cancelled', 'Cancelled.')
      if (files.length >= MAX_ENTRIES) { more = true; return }
      const full = join(dir, e.name)
      if (e.isDirectory()) { if (depth < MAX_DEPTH) await visit(full, depth + 1); else more = true }
      // "~$Book.xlsx" is Excel's note that the file is open, not data.
      else if (e.isFile() && !e.name.startsWith('~$') && !e.name.startsWith('.')) {
        try { const s = await stat(full); files.push({ path: full, name: e.name, folder: dir + sep, size: s.size, modified: s.mtimeMs, created: s.birthtimeMs }) } catch { /* gone meanwhile */ }
      }
    }
  }
  await visit(root, 0)
  return { files, more }
}
