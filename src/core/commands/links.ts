/**
 * Links to other workbooks: typing them, taking new values over, Change Source and Break Link. The
 * values come from the caller (the window reads the file once the user has allowed it); nothing here
 * opens anything.
 */
import { MAX_COLS, type RangeAddress } from '../model/address'
import type { CellData, CellValue } from '../model/types'
import { commitHooks, type Workbook } from '../model/workbook'
import { tokenize } from '../engine/tokenizer'
import { askedLinks, collectLink, isBookLink, linkOutline, linkRefs, linkUses, readLinks, renumberLinks, resolvePath, sameName, samePath, setFolder, type LinkUse, type WorkbookLink } from '../links'
import type { CmdOpts } from './index'
import { rewriteFormulas } from './tableRefs'

/** A typed formula (without "=") as the model keeps it. A workbook it names for the first time becomes a link. */
export function typedFormula(wb: Workbook, formula: string): string {
  const r = readLinks(wb.links, formula, (name) => !!wb.getSheetByName(name), wb.folder)
  if (r.links !== wb.links) wb.setLinks(r.links)
  return r.formula
}

/**
 * The workbook is in `folder` now (opened from there, or about to be saved there). Not a change of
 * the document; the window with a replica takes over what this returns.
 */
export function placeWorkbook(wb: Workbook, folder: string | null): { list: readonly WorkbookLink[]; folder?: string } {
  setFolder(wb, folder ?? undefined)
  return { list: linkOutline(wb.links), ...(wb.folder === undefined ? {} : { folder: wb.folder }) }
}

/** What happens with the links when the workbook opens. */
export function setLinkUpdates(wb: Workbook, when: 'ask' | 'never' | 'always', opts?: CmdOpts): void {
  if ((wb.props.updateLinks ?? 'ask') !== when) wb.transact(opts?.label ?? 'Startup prompt', () => wb.setWorkbookProps({ ...wb.props, updateLinks: when === 'ask' ? undefined : when }), opts?.origin ?? 'user')
}

// Formulas that were typed, filled or pasted may need cells of a linked workbook that nobody read yet.
commitHooks.push((wb, cs) => {
  const names = cs.names && !cs.links
  if (!wb.links.length || !(cs.cells.size || names)) return
  const links = askedLinks(wb, cs.cells, names)
  if (links) wb.setLinks(links)
})

/** The workbooks a typed text refers to. */
export const readTypedLinks = (wb: Workbook, text: string): { links: readonly WorkbookLink[] } =>
  readLinks([], text.replace(/^=/, ''), (name) => !!wb.getSheetByName(name), wb.folder)

export interface LinkInfo {
  index: number
  path: string
  /** Kept in the file, but not a workbook this app can read (DDE, OLE). */
  other?: string
  /** Sheets the last update did not find. */
  missing: string[]
  /** Some of its values were never read. */
  unread: boolean
  used: boolean
}
export function linkList(wb: Workbook): LinkInfo[] {
  const uses = linkUses(wb)
  return wb.links.map((l, index) => ({
    index, path: l.path, ...(l.other ? { other: l.other.label } : {}), missing: l.sheets.filter((s) => s.missing).map((s) => s.name),
    unread: unreadPart(l, uses[index]), used: uses[index].areas.length + uses[index].names.length > 0
  }))
}

function unreadPart(l: WorkbookLink, use: LinkUse): boolean {
  if (!isBookLink(l)) return false
  return (use.names.length > 0 && !l.names.length) || use.areas.some((a) => { const s = l.sheets.find((x) => sameName(x.name, a.sheet)); return !s?.cells || !!s.asked }) || l.sheets.some((s) => s.asked)
}

export { linkUses }

export interface LinkUpdate { index: number; link: WorkbookLink }

/**
 * New values read from linked workbooks. `join`: they belong to the step just made (a formula that
 * was typed), so that one Undo takes both back; otherwise an update is a step of its own.
 */
export function applyLinks(wb: Workbook, updates: LinkUpdate[], join = false, opts?: CmdOpts): void {
  const next = wb.links.map((l, i) => {
    const u = updates.find((x) => x.index === i)
    return !u || !isBookLink(l) ? l : { ...u.link, path: u.link.path || l.path }
  })
  if (!updates.length) return
  const run = () => wb.unguarded(() => wb.setLinks(next))
  if (join) wb.transactInto(wb.historyToken, 'Update values', run, 'user')
  else wb.transact(opts?.label ?? 'Update values', run, opts?.origin ?? 'user')
}

/** Point a link at another workbook. Its old values stay until they are updated. Joins a link to that file if there is one. */
export function changeLinkSource(wb: Workbook, index: number, path: string, link?: WorkbookLink, opts?: CmdOpts): void {
  const l = wb.links[index]
  if (!isBookLink(l)) throw new Error('This link cannot be changed here.')
  const to = resolvePath(path, wb.folder)
  const same = wb.links.findIndex((x, i) => i !== index && isBookLink(x) && samePath(resolvePath(x.path, wb.folder), to))
  wb.transact(opts?.label ?? 'Change source', () => wb.unguarded(() => {
    const own: WorkbookLink = link ? { ...link, path: to } : { ...l, path: to }
    wb.setLinks(wb.links.map((x, i) => (i === index ? own : x)))
    if (same < 0) return
    // Two links to one file: the formulas of this one use the other from now on.
    const target = wb.links[same]
    const sheets = [...target.sheets, ...own.sheets.filter((s) => !target.sheets.some((t) => t.name.toLowerCase() === s.name.toLowerCase()))]
    wb.setLinks(wb.links.map((x, i) => (i === same ? { ...target, sheets } : x)))
    removeLinks(wb, new Set([index]), (n) => (n === index + 1 ? same + 1 : n))
  }), opts?.origin ?? 'user')
}

/** Take links out of the list and renumber the rest in every formula. `map`: where references to a removed one go first. */
function removeLinks(wb: Workbook, gone: Set<number>, map: (n: number) => number = (n) => n): void {
  const left = wb.links.map((_, i) => i).filter((i) => !gone.has(i))
  const to = (n: number) => { const at = left.indexOf(map(n) - 1); return at < 0 ? null : at + 1 }
  rewriteFormulas(wb, (f) => f.includes("'["), (f) => renumberLinks(f, to))
  wb.setLinks(left.map((i) => wb.links[i]))
}

/** Replace the formulas that use the links by their values, and forget the links. Returns the number of cells changed. */
export function breakLinks(wb: Workbook, indices: number[], opts?: CmdOpts): number {
  const gone = new Set(indices.filter((i) => wb.links[i]))
  if (!gone.size) return 0
  const uses = (f: string) => f.includes("'[") && linkRefs(f).some((r) => gone.has(r.link - 1))
  const names = new Set(wb.names.filter((n) => uses(n.formula)).map((n) => n.name.toUpperCase()))
  // Names that refer to those names too.
  const byName = (f: string) => names.size > 0 && tokenize(f).some((t) => (t.type === 'name' || t.type === 'function') && names.has(t.text.slice(t.text.lastIndexOf('!') + 1).toUpperCase()))
  for (let more = true; more;) {
    more = false
    for (const n of wb.names) if (!names.has(n.name.toUpperCase()) && byName(n.formula)) { names.add(n.name.toUpperCase()); more = true }
  }
  const edits: { sheetId: string; row: number; col: number; data: CellData }[] = []
  for (const sheet of wb.sheets) {
    const boxes: RangeAddress[] = [], anchors = new Set<number>()
    const plain = (row: number, col: number, value: CellValue, styleId?: number) => edits.push({ sheetId: sheet.id, row, col, data: { value, ...(styleId ? { styleId } : {}) } })
    for (const [k, c] of sheet.cells) {
      if (c.formula === undefined || !(uses(c.formula) || byName(c.formula))) continue
      const row = Math.floor(k / MAX_COLS), col = k % MAX_COLS
      if (c.arrayRange) boxes.push(c.arrayRange)
      else { anchors.add(k); plain(row, col, c.value, c.styleId) }
    }
    // The cells a dynamic array fills become values with it.
    if (anchors.size) for (const [k, c] of sheet.cells) if (c.spillParent && anchors.has(c.spillParent.row * MAX_COLS + c.spillParent.col)) plain(Math.floor(k / MAX_COLS), k % MAX_COLS, c.value, c.styleId)
    const done = new Set<number>()
    for (const b of boxes) for (let row = b.start.row; row <= b.end.row; row++) for (let col = b.start.col; col <= b.end.col; col++) {
      if (done.has(row * MAX_COLS + col)) continue
      done.add(row * MAX_COLS + col)
      const c = sheet.getCell(row, col)
      if (c) plain(row, col, c.value, c.styleId)
    }
  }
  const label = opts?.label ?? (gone.size > 1 ? 'Break links' : 'Break link')
  wb.transact(label, () => {
    for (const e of edits) wb.setCell(e.sheetId, e.row, e.col, e.data)
    if (names.size) wb.setNames(wb.names.filter((n) => !names.has(n.name.toUpperCase())))
    removeLinks(wb, gone)
  }, opts?.origin ?? 'user')
  return edits.length
}

/** The values of a workbook that was read for one of the links. */
export function linkFrom(wb: Workbook, index: number, book: Workbook, path: string): LinkUpdate {
  return { index, link: collectLink(book, linkUses(wb)[index] ?? { areas: [], names: [] }, path) }
}
