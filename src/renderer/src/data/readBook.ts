/** Reads another workbook from disk (or the web) into memory, without opening it in the window. */
import { importXlsx } from '@core/io/xlsx'
import { importXlsxFast } from '@core/io/fastImport'
import { importCsv } from '@core/io/csv'
import { isWebPath, splitPath } from '@core/links'
import type { Workbook } from '@core/model/workbook'
import type { DataFailure, Reply } from '../../../shared/dataSources'
import { TEXT_TABLE } from '../../../shared/fileTypes'
import { workerScan } from '../files/openWorkbook'
import { readable } from '../files/foreign'
import { unlock } from '../files/lock'
import { dataApi } from './access'

export class ReadError extends Error {
  constructor(readonly failure: DataFailure, message: string) { super(message) }
}

export async function got<T>(r: Promise<Reply<T>> | undefined): Promise<T> {
  if (!r) throw new ReadError('failed', 'Other files cannot be read here.')
  const v = await r
  if ('failure' in v) throw new ReadError(v.failure, v.message)
  return v.ok
}

const MAX_BOOK = 200 * 1024 * 1024

/** The bytes at a path or web address. The main process refuses what the document may not read. */
export async function readBytes(path: string, id: string = crypto.randomUUID()): Promise<Uint8Array> {
  return isWebPath(path) ? (await got(dataApi()?.web(id, path, { maxBytes: MAX_BOOK, timeoutMs: 120_000 }))).bytes : (await got(dataApi()?.file(id, path))).bytes
}

/** A workbook with its stored values. Asks for the password of an encrypted one; null when the user gives up. */
export async function bookFrom(raw: Uint8Array, path: string): Promise<Workbook | null> {
  const name = splitPath(isWebPath(path) ? path.replace(/[?#].*$/, '') : path).file
  const file = await unlock(raw, name)
  if (!file) return null
  if (file.lock) window.api?.security?.release?.(file.lock)
  if (TEXT_TABLE.test(name)) return importCsv(file.bytes, { sheetName: name.replace(/\.[^.]+$/, '').slice(0, 31), delimiter: /\.tsv$/i.test(name) ? '\t' : undefined })
  const { bytes } = await readable(file.bytes, name)
  return importXlsxFast(bytes.slice(), { scan: workerScan }).catch(() => importXlsx(bytes))
}

export const readBook = async (path: string): Promise<Workbook | null> => bookFrom(await readBytes(path), path)
