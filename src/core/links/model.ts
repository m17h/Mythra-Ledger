/**
 * Links to other workbooks. A formula holds a link by number ('[2]Sheet1'!A1 is the second entry of
 * `Workbook.links`, as in an Excel file); the entry says where that workbook is and the values last
 * read from it. The engine calculates from those values only: nothing here ever opens a file.
 */
import type { CellValue } from '../model/types'

/** Values of a sheet of the other workbook, by row and then by column. */
export interface LinkCells { rows: number[]; cols: number[]; values: CellValue[] }
export interface LinkSheet {
  name: string
  /** Missing: this sheet's values were never read. An empty list: read, and blank. */
  cells?: LinkCells
  /** Areas new formulas refer to that were not read with the rest (as in `areaKey`): #REF! until they are. */
  asked?: string[]
  /** The last update did not find this sheet. */
  missing?: true
}
/** A name defined there; `refersTo` has no "=" and is written from that workbook's point of view. */
export interface LinkName { name: string; refersTo?: string; /** Local to this sheet. */ sheet?: string }
export interface WorkbookLink {
  /** An absolute path, a web address, or a path relative to this workbook's folder. */
  path: string
  sheets: LinkSheet[]
  names: LinkName[]
  /** Just opened: the absolute path an Excel file gives next to a relative one (see `setFolder`). */
  absolute?: string
  /** A DDE or OLE link: kept in the file (this part of it), but nothing can be read from it here. */
  other?: { part: string; label: string }
}

export const isBookLink = (l: WorkbookLink | undefined): l is WorkbookLink => !!l && !l.other

const WEB = /^https?:\/\//i
export const isWebPath = (path: string): boolean => WEB.test(path)
export const isAbsolutePath = (path: string): boolean => /^(?:[a-z]:[\\/]|[\\/])/i.test(path) || WEB.test(path)
/** \\server\share or //server/share: reading it signs in to that server. */
export const isNetworkPath = (path: string): boolean => /^[\\/]{2}/.test(path)

/** Folder (with the separator at its end, '' when there is none) and file name. */
export function splitPath(path: string): { dir: string; file: string } {
  const at = Math.max(path.lastIndexOf('/'), path.lastIndexOf('\\'))
  return { dir: path.slice(0, at + 1), file: path.slice(at + 1) }
}

/** "a/./b/../c" without the dots. Never leaves the root. */
function tidy(path: string): string {
  const web = /^https?:\/\/[^/]*/i.exec(path)?.[0]
  const root = web ?? /^(?:[a-z]:|[\\/]{2}[^\\/]+[\\/][^\\/]+)?/i.exec(path)![0]
  const sep = !web && path.includes('\\') ? '\\' : '/'
  const out: string[] = []
  for (const part of path.slice(root.length).split(web ? '/' : /[\\/]/)) {
    if (part === '.') continue
    if (part === '..') { if (out.length > 1) out.pop(); continue }
    out.push(part)
  }
  return root + out.join(sep)
}

/** The absolute path of `path`, seen from `folder` (of the workbook with the link). */
export function resolvePath(path: string, folder?: string): string {
  if (!folder || isAbsolutePath(path)) {
    // "/Users/x.xlsx" in a file means the same drive when it was made on Windows.
    if (folder && /^[a-z]:/i.test(folder) && /^[\\/](?![\\/])/.test(path)) return tidy(folder.slice(0, 2) + path.replace(/\//g, '\\'))
    return isAbsolutePath(path) ? tidy(path) : path
  }
  const win = folder.includes('\\')
  const base = /[\\/]$/.test(folder) ? folder : folder + (win ? '\\' : '/')
  return tidy(base + (win ? path.replace(/\//g, '\\') : path.replace(/\\/g, '/')))
}

const decode = (s: string): string => { try { return decodeURIComponent(s) } catch { return s } }

/** The path a relationship of an Excel file points at ("file:///C:\a%20b\c.xlsx", "sub/c.xlsx", …). */
export function pathFromTarget(target: string): string {
  if (WEB.test(target)) return target
  const file = /^file:(.*)$/i.exec(target)?.[1]
  if (file === undefined) return decode(target)
  const rest = decode(file)
  // file:///C:\x  file:///\\server\share  file://server/share  file:///Users/x
  const local = /^\/{0,3}([a-z]:[\\/].*|\\\\.*)$/i.exec(rest)
  if (local) return local[1]
  return rest.startsWith('///') ? rest.slice(2) : rest
}

const encodePath = (path: string): string => path.replace(/[%\s#?<>"^`{}|]/g, (c) => encodeURIComponent(c))

/** The relationship targets for `path` in a workbook saved in `folder`: relative first when it is in or below it. */
export function targetsFromPath(path: string, folder?: string): { target: string; absolute?: string } {
  if (WEB.test(path)) return { target: path }
  if (!isAbsolutePath(path)) return { target: encodePath(path.replace(/\\/g, '/')) }
  const absolute = `${/^\/(?!\/)/.test(path) ? 'file://' : 'file:///'}${encodePath(path)}`
  if (folder) {
    const base = (/[\\/]$/.test(folder) ? folder : folder + '/').replace(/\\/g, '/')
    const at = path.replace(/\\/g, '/')
    const same = /^[a-z]:/i.test(base) ? at.toLowerCase().startsWith(base.toLowerCase()) : at.startsWith(base)
    if (same) return { target: encodePath(at.slice(base.length)), absolute }
  }
  return { target: absolute }
}

/** Two paths of the same file, as far as their text says. */
export const samePath = (a: string, b: string): boolean => a.replace(/\\/g, '/').toLowerCase() === b.replace(/\\/g, '/').toLowerCase()

export const sameName = (a: string, b: string): boolean => a.toLowerCase() === b.toLowerCase()

/**
 * The workbook lives in `folder` now (opened from there or saved to it): relative paths of links are
 * made absolute, so that they go on meaning the same file wherever the workbook is saved next. Only
 * text is compared here; no file is looked at.
 */
export function setFolder(wb: { folder?: string; links: readonly WorkbookLink[] }, folder: string | undefined): void {
  const base = wb.folder ?? folder
  if (wb.links.some((l) => l.absolute !== undefined || !isAbsolutePath(l.path)))
    wb.links = wb.links.map(({ absolute, ...l }) => (l.other ? l : { ...l, path: base || absolute === undefined ? resolvePath(l.path, base) : absolute }))
  if (folder !== undefined) wb.folder = folder
}

/** Links without the values read from them: what windows and dialogs need. */
export const linkOutline = (links: readonly WorkbookLink[]): WorkbookLink[] =>
  links.map((l) => ({ ...l, sheets: l.sheets.map(({ cells, ...s }) => (cells ? { ...s, cells: { rows: [], cols: [], values: [] } } : s)) }))

/** Rough size of a link's values, for undo. */
export const linkBytes = (links: readonly WorkbookLink[]): number => links.reduce((n, l) => n + 200 + l.sheets.reduce((k, s) => k + 100 + (s.cells?.values.length ?? 0) * 32, 0), 0)
