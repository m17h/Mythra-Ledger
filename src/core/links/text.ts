/**
 * The two ways to write a reference to another workbook: by number in the model and in files
 * ('[1]Sheet1'!A1, '[1]'!Rate), by path for people ('C:\data\[Book.xlsx]Sheet1'!A1,
 * 'C:\data\Book.xlsx'!Rate).
 */
import { isBookLink, resolvePath, sameName, samePath, splitPath, type WorkbookLink } from './model'

const QUOTED = `'(?:[^']|'')*'`
const TEXT = `"(?:[^"]|"")*"`
/** A quoted sheet prefix of the model: number, sheets ('' in front of a name of that workbook). */
const BY_NUMBER = new RegExp(`${TEXT}|'\\[(\\d+)\\]((?:[^'\\[\\]]|'')*)'!`, 'g')
const BY_PATH = new RegExp(`${TEXT}|(${QUOTED})!|(?<![\\w\\]\\[.\\u0080-\\uFFFF]|\\[@)(\\[[^\\[\\]'"]+\\][\\w.\\u0080-\\uFFFF]*(?::[\\w.\\u0080-\\uFFFF]+)?)!|(?<![\\w\\]\\[.\\u0080-\\uFFFF'!]|\\[@)([\\w.\\-\\u0080-\\uFFFF]+\\.(?:xl[a-z]{1,3}|ods|csv|txt))!`, 'gi')
const BOOK_FILE = /\.(?:xl[a-z]{1,3}|ods|csv|txt|numbers)$/i

/** The numbers of the links a formula uses (with the sheet part of each reference). */
export function linkRefs(formula: string): { link: number; sheets: string }[] {
  if (!formula.includes("'[")) return []
  return [...formula.matchAll(BY_NUMBER)].flatMap((m) => (m[1] === undefined ? [] : [{ link: Number(m[1]), sheets: m[2].replace(/''/g, "'") }]))
}

const esc = (s: string): string => s.replace(/'/g, "''")

/** A formula (without "=") as people read it. References to unknown links stay as they are. */
export function showLinks(links: readonly WorkbookLink[] | undefined, formula: string): string {
  if (!links?.length || !formula.includes("'[")) return formula
  return formula.replace(BY_NUMBER, (m, n: string | undefined, sheets: string) => {
    const l = n === undefined ? undefined : links[Number(n) - 1]
    if (!l) return m
    if (l.other) return m
    const { dir, file } = splitPath(l.path)
    const plain = (s: string) => /^[A-Za-z_\u0080-\uFFFF][\w.\u0080-\uFFFF]*$/.test(s)
    if (!sheets) return !dir && plain(file) ? `${file}!` : `'${esc(dir + file)}'!`
    return !dir && plain(file) && plain(sheets) ? `[${file}]${sheets}!` : `'${esc(dir)}[${esc(file)}]${sheets}'!`
  })
}

/**
 * A typed formula with paths replaced by link numbers. Workbooks not linked yet are added to
 * `links`, which is returned as given when nothing changed. `isSheet` says which names are sheets
 * of this workbook ('Data.csv'!A1 can be one).
 */
export function readLinks(links: readonly WorkbookLink[], formula: string, isSheet: (name: string) => boolean, folder?: string): { formula: string; links: readonly WorkbookLink[] } {
  if (!formula.includes('!') || !/\[|\.(?:xl|ods|csv|txt)/i.test(formula)) return { formula, links }
  let list = links
  const numberOf = (dir: string, file: string, sheets: string): number => {
    const path = resolvePath(dir + file, dir ? undefined : folder)
    let i = list.findIndex((l) => isBookLink(l) && (dir ? samePath(resolvePath(l.path, folder), path) : sameName(splitPath(l.path).file, file)))
    if (i < 0) { i = list.length; list = [...list, { path, sheets: [], names: [] }] }
    const missing = sheets.split(':').filter((s) => s && !list[i].sheets.some((x) => sameName(x.name, s)))
    if (missing.length) list = list.map((l, k) => (k === i ? { ...l, sheets: [...l.sheets, ...missing.map((name) => ({ name }))] } : l))
    return i + 1
  }
  const convert = (body: string): string | null => {
    const m = /^(.*)\[([^\[\]]+)\]([^\[\]]*)$/s.exec(body)
    if (m) {
      const [, dir, file, sheets] = m
      // by number already: text of the model, passed on by a command
      if (!dir && /^\d+$/.test(file) && links[Number(file) - 1]) return `'[${file}]${esc(sheets)}'!`
      return `'[${numberOf(dir, file, sheets)}]${esc(sheets)}'!`
    }
    if (!BOOK_FILE.test(body) || isSheet(body)) return null
    const { dir, file } = splitPath(body)
    return `'[${numberOf(dir, file, '')}]'!`
  }
  const out = formula.replace(BY_PATH, (m, quoted?: string, open?: string, name?: string) => {
    if (quoted !== undefined) return convert(quoted.slice(1, -1).replace(/''/g, "'")) ?? m
    if (open !== undefined) return convert(open) ?? m
    if (name !== undefined) return convert(name) ?? m
    return m
  })
  return { formula: out, links: list }
}

/** Every reference to a link in a formula renumbered (null: that link is going away, its references become #REF!). */
export function renumberLinks(formula: string, to: (n: number) => number | null): string {
  if (!formula.includes("'[")) return formula
  return formula.replace(BY_NUMBER, (m, n: string | undefined, sheets: string) => {
    if (n === undefined) return m
    const next = to(Number(n))
    return next === null ? m : `'[${next}]${sheets}'!`
  })
}

/** A name of the other workbook, as a formula of this one: its sheets get the link's number. */
export function nameFormula(refersTo: string, link: number): string {
  return refersTo.replace(/^=/, '').replace(new RegExp(`${TEXT}|(${QUOTED})!|(?<![\\w.\\]\\[\\u0080-\\uFFFF])([A-Za-z_\\u0080-\\uFFFF][\\w.\\u0080-\\uFFFF]*(?::[A-Za-z_][\\w.]*)?)!`, 'g'), (m, quoted?: string, plain?: string) => {
    const sheet = quoted !== undefined ? quoted.slice(1, -1) : plain
    return sheet === undefined || sheet.startsWith('[') ? m : `'[${link}]${sheet}'!`
  })
}
