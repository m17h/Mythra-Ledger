/** Opening the workbooks of other programs and of old versions of Excel: see README.md in core/io. */
import { fileKind, type FileKind } from './detect'
import { odsToPackage } from './ods'
import { xlsToPackage } from './xls'
import { xlsbToPackage } from './xlsb'

export interface Converted {
  /** The workbook as an .xlsx package. */
  bytes: Uint8Array
  /** What it does not have of the original: "2 charts", "macros". */
  lost: string[]
}
export const isForeign = (kind: FileKind): boolean => kind === 'xls' || kind === 'xlsb' || kind === 'ods'

/** Undefined for files that need no conversion. Errors are for the user to read. */
export async function convertForeign(bytes: Uint8Array): Promise<Converted | undefined> {
  const kind = fileKind(bytes), read = kind === 'xls' ? xlsToPackage : kind === 'xlsb' ? xlsbToPackage : kind === 'ods' ? odsToPackage : undefined
  if (!read) return undefined
  try {
    const book = await read(bytes)
    return { bytes: await book.package(), lost: book.lost.list() }
  } catch (error) {
    // Plain errors have a message of the readers; anything else comes from contents that make no sense.
    if (error instanceof Error && error.constructor === Error) throw error
    throw new Error('This workbook is damaged and cannot be opened.')
  }
}
