/** References to other workbooks typed into dialogs ('C:\data\[Book.xlsx]Sheet1'!A1:B9). */
import { linkedPlaces } from '@core/commands'
import { collectLink, isAbsolutePath, resolvePath, splitPath, type LinkUse, type WorkbookLink } from '@core/links'
import type { Workbook } from '@core/model/workbook'
import { fileSource } from '../../../shared/dataSources'
import { useDoc } from '../state/doc'
import { allow, dataApi } from './access'
import { linkSource } from './links'
import { readBook } from './readBook'

export const isOutside = (text: string): boolean => {
  const p = linkedPlaces(useDoc.getState().workbook, text)
  return p.places.length + p.names.length > 0
}

/** Choose a workbook: the start of a reference to its first sheet, or null when cancelled. */
export async function pickReference(): Promise<string | null> {
  const wb = useDoc.getState().workbook, path = await dataApi()?.pick('workbook', wb.folder)
  if (!path) return null
  await allow(wb, [fileSource(path)])
  const book = await readBook(path)
  if (!book) return null
  const { dir, file } = splitPath(path), sheet = book.sheets.find((s) => !s.props.hidden && !s.props.chartSheet) ?? book.sheets[0]
  return `'${`${dir}[${file}]${sheet.name}`.replace(/'/g, "''")}'!`
}

/** The values of other workbooks these references ask for. The user typed them, so they may be read. */
export async function readReferences(wb: Workbook, refs: string[]): Promise<WorkbookLink[]> {
  let links: readonly WorkbookLink[] = []
  const uses: LinkUse[] = []
  for (const ref of refs) {
    const p = linkedPlaces(wb, ref, links)
    links = p.links
    for (const a of p.places) (uses[a.link] ??= { areas: [], names: [] }).areas.push({ sheet: a.sheet, r1: a.range.start.row, c1: a.range.start.col, r2: a.range.end.row, c2: a.range.end.col })
    for (const n of p.names) (uses[n.link] ??= { areas: [], names: [] }).names.push(n.name)
  }
  const out: WorkbookLink[] = []
  for (const [i, l] of links.entries()) {
    const path = resolvePath(l.path, wb.folder)
    if (!isAbsolutePath(path)) throw new Error(`Give the folder of “${l.path}” too, or choose it with Browse.`)
    await allow(wb, [linkSource(path)])
    const book = await readBook(path)
    if (!book) throw new Error(`“${splitPath(path).file}” was not opened.`)
    const link = collectLink(book, uses[i], path), gone = link.sheets.find((s) => s.missing)
    if (gone) throw new Error(`“${splitPath(path).file}” has no sheet named “${gone.name}”.`)
    out.push(link)
  }
  return out
}
