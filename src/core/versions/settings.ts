/**
 * What else is different between two states of a sheet or a workbook, in a line each: sizes, charts,
 * tables, rules, page setup. Things are found again by their name, else by their place among their
 * kind; ids and what only says how a file wrote something do not count.
 */
import { colToLetters, formatRange, keyToAddress, MAX_ROWS, type CellAddress, type RangeAddress } from '../model/address'
import type { Axis, Moves } from './lines'
import type { Sheet } from '../model/sheet'
import type { SheetProps } from '../model/types'
import type { Workbook } from '../model/workbook'
import { DEFAULT_MARGINS } from '../print/paper'
import { mapSheetRefs } from '../shapes/refs'
import { TEXT_SIZE } from '../shapes/render'
import type { ObjectAnchor, ShapeText, TextLook } from '../shapes/types'

/** Not something the user sees or set. */
const SILENT = new Set(['id', 'ids', 'native', 'copyOf', 'extra', 'person', 'cache', 'cellIndex', 'report', 'output', 'last', 'group', 'z', 'pivots', 'table', 'column', 'sheetId', 'query', 'priority', 'raw', 'broken', 'hash', 'salt', 'spin', 'from3d', 'seen'])
/** Px, which a file rounds. */
const PLACE = new Set(['dx', 'dy', 'x', 'y', 'w', 'h'])
const empty = (v: unknown): boolean => v === undefined || v === null || v === false || v === '' || (typeof v === 'object' && Object.entries(v as object).every(([k, x]) => SILENT.has(k) || empty(x)))
export function alike(a: unknown, b: unknown, key = ''): boolean {
  if (Object.is(a, b) || (PLACE.has(key) && (a ?? 0) === (b ?? 0))) return true
  if (typeof a === 'number' && typeof b === 'number') return Math.abs(a - b) <= (PLACE.has(key) ? 2 : 1e-6 * Math.max(1, Math.abs(a), Math.abs(b)))
  if (typeof a === 'string' && typeof b === 'string') return /^#[0-9a-f]{6}$/i.test(a) && a.toUpperCase() === b.toUpperCase()
  if (a && b && typeof a === 'object' && typeof b === 'object') {
    if (Array.isArray(a) || Array.isArray(b)) return Array.isArray(a) && Array.isArray(b) && a.length === b.length && a.every((x, i) => alike(x, b[i], key))
    const x = a as Record<string, unknown>, y = b as Record<string, unknown>
    return [...new Set([...Object.keys(x), ...Object.keys(y)])].every((k) => SILENT.has(k) || alike(x[k], y[k], k))
  }
  return empty(a) && empty(b)
}

const isCell = (v: unknown): v is CellAddress => !!v && typeof v === 'object' && Number.isInteger((v as CellAddress).row) && Number.isInteger((v as CellAddress).col)
const isRange = (v: unknown): v is RangeAddress => !!v && typeof v === 'object' && isCell((v as RangeAddress).start) && isCell((v as RangeAddress).end)
/** Something of the older sheet at the lines it would be on now. Ranges that were deleted go. */
function moved<T>(value: T, m: Moves): T {
  if (!m.rows && !m.cols) return value
  const v: unknown = value
  if (isRange(v)) {
    const r = m.rows ? m.rows.span(v.start.row, v.end.row) : [v.start.row, v.end.row], c = m.cols ? m.cols.span(v.start.col, v.end.col) : [v.start.col, v.end.col]
    return (r && c ? { start: { row: r[0], col: c[0] }, end: { row: r[1], col: c[1] } } : null) as T
  }
  if (isCell(v)) { const row = m.rows ? m.rows.now(v.row) : v.row, col = m.cols ? m.cols.now(v.col) : v.col; return { ...v, row, col } as T }
  if (Array.isArray(v)) return v.map((x) => moved(x, m)).filter((x) => x !== null) as T
  return (v && typeof v === 'object' ? Object.fromEntries(Object.entries(v).map(([k, x]) => [k, moved(x, m)])) : v) as T
}
const FORMULAS = new Set(['formula', 'values', 'formulas', 'calculatedFormula', 'totalsFormula', 'source'])
function followed<T>(v: T, f: (s: string) => string, key = ''): T {
  if (typeof v === 'string') return (FORMULAS.has(key) ? f(v) : v) as T
  if (Array.isArray(v)) return v.map((x) => followed(x, f, key)) as T
  return v && typeof v === 'object' ? Object.fromEntries(Object.entries(v).map(([k, x]) => [k, followed(x, f, k)])) as T : v
}

/** "3, 5–8": lines as the headings show them. */
function lineNames(lines: number[], axis: Axis): string {
  const name = (i: number) => (axis === 'row' ? String(i + 1) : colToLetters(i)), out: string[] = []
  lines.sort((a, b) => a - b)
  for (let i = 0; i < lines.length;) { let j = i; while (lines[j + 1] === lines[j] + 1) j++; out.push(j === i ? name(lines[i]) : `${name(lines[i])}–${name(lines[j])}`); i = j + 1 }
  return out.length > 6 ? `${out.slice(0, 6).join(', ')} and more` : out.join(', ')
}
interface Thing { key?: string; label: string; v: unknown }
/** Which of them are new, gone or different. */
function things(what: string, was: Thing[], now: Thing[]): string[] {
  const out: string[] = [], left = [...now]
  let rest: Thing[] = []
  const take = (find: (t: Thing) => boolean): Thing | undefined => { const i = left.findIndex(find); return i < 0 ? undefined : left.splice(i, 1)[0] }
  for (const t of was) if (!take((x) => x.key === t.key && alike(t.v, x.v))) rest.push(t)
  const still: Thing[] = []
  // A file names what has no name ("Chart 1").
  rest = rest.filter((t) => !take((x) => !x.key !== !t.key && alike({ ...t.v as object, name: undefined }, { ...x.v as object, name: undefined })))
  for (const t of rest) { const x = t.key ? take((y) => y.key === t.key) : undefined; if (x) out.push(`${what} ${x.label} changed`); else still.push(t) }
  // Without a name in common: a thing of another name, or without one, in the same place among its kind.
  for (const t of still) {
    const x = take((y) => !y.key || !t.key) ?? take((y) => alike(strip(t.v), strip(y.v)))
    out.push(x ? `${what} ${x.label} changed` : `${what} ${t.label} deleted`)
  }
  return [...out, ...left.map((t) => `${what} ${t.label} added`)].map((s) => s.replace(/ {2,}/g, ' '))
}
/** An object as it looks, however it is written down: where its size is its own, the cells at its other end do not count, and text says all of its look. */
function drawn<T extends { anchor: ObjectAnchor }>(o: T): T {
  const { from, to, ext, at } = o.anchor, text = (o as { text?: ShapeText }).text, full = (l: TextLook | undefined): TextLook => ({ size: TEXT_SIZE, color: 'tx1', ...text?.look, ...l })
  return {
    ...o, anchor: at ? { at, ext } : ext ? { from, ext } : { from, to },
    ...(text ? { text: { ...text, look: undefined, paras: text.paras.map((p) => ({ ...p, ...(p.runs.length ? { runs: p.runs.map(full), end: undefined } : { end: full(p.end) }) })) } } : {})
  }
}
const strip = (v: unknown): unknown => (v && typeof v === 'object' ? { ...v, name: undefined, title: undefined } : v)
const MOST = 30
const short = (list: string[]): string[] => (list.length > MOST ? [...list.slice(0, MOST), `and ${list.length - MOST} more`] : list)
const quote = (s: string | undefined): string => (s ? `“${s.slice(0, 60)}”` : '')
const numbered = <T,>(list: readonly T[] | undefined, of: (v: T, i: number) => { name?: string; key?: string }): Thing[] => (list ?? []).map((v, i) => { const made = of(v, i), { name } = made; return { key: 'key' in made ? made.key : name?.toLowerCase(), label: quote(name), v } })

/** What a file writes out although nobody set it. */
const PLAIN: NonNullable<SheetProps['print']> = { orientation: 'portrait', scale: 100, margins: DEFAULT_MARGINS, pageOrder: 'downThenOver' }
const PAGE: [string, (keyof NonNullable<SheetProps['print']>)[]][] = [
  ['print area', ['printArea', 'extraPrintAreas']], ['print titles', ['printTitlesRows', 'printTitlesCols']], ['page breaks', ['rowBreaks', 'colBreaks']],
  ['header or footer', ['header', 'footer', 'differentFirst', 'differentOddEven', 'firstHeader', 'firstFooter', 'evenHeader', 'evenFooter', 'hfAlignWithMargins', 'hfScaleWithDoc']],
  ['orientation', ['orientation']], ['paper size', ['paperSize']], ['margins', ['margins']], ['scaling', ['scale', 'fitToWidth', 'fitToHeight']],
  ['what is printed', ['gridlines', 'headings', 'comments', 'blackAndWhite', 'centerHorizontally', 'centerVertically', 'firstPageNumber', 'pageOrder']]
]

export function sheetSettings(o: Sheet, n: Sheet, m: Moves, follow: (f: string) => string): string[] {
  const out: string[] = [], a = o.props, b = n.props, at = <T,>(v: T): T => moved(v, m)
  const say = (same: boolean, text: string): void => { if (!same) out.push(text) }
  // ----- lines -----
  const sizes = (axis: Axis, was: Iterable<[number, number]>, now: { get(i: number): number | undefined; [Symbol.iterator](): Iterator<[number, number]> }, base: number, baseNow: number): number[] => {
    const move = axis === 'row' ? m.rows : m.cols, changed: number[] = [], seen = new Set<number>()
    for (const [i, px] of was) { const k = move ? move.now(i) : i; if (k < 0) continue; seen.add(k); if (Math.abs((now.get(k) ?? baseNow) - px) > 1.5) changed.push(k) }
    for (const [k, px] of now) if (!seen.has(k) && (!move || move.was(k) >= 0) && Math.abs(px - base) > 1.5) changed.push(k)
    return changed
  }
  const heights = sizes('row', o.rowHeights, n.rowHeights, a.defaultRowHeight, b.defaultRowHeight), widths = sizes('col', o.colWidths, n.colWidths, a.defaultColWidth, b.defaultColWidth)
  if (heights.length) out.push(`Height of ${heights.length === 1 ? 'row' : 'rows'} ${lineNames(heights, 'row')} changed`)
  if (widths.length) out.push(`Width of ${widths.length === 1 ? 'column' : 'columns'} ${lineNames(widths, 'col')} changed`)
  if (Math.abs(a.defaultRowHeight - b.defaultRowHeight) > 1.5) out.push('Default row height changed')
  if (Math.abs(a.defaultColWidth - b.defaultColWidth) > 1.5) out.push('Default column width changed')
  for (const [axis, was, now] of [['row', o.hiddenRows, n.hiddenRows], ['col', o.hiddenCols, n.hiddenCols]] as const) {
    const move = axis === 'row' ? m.rows : m.cols, then = new Set([...was].map((i) => (move ? move.now(i) : i)).filter((i) => i >= 0)), word = axis === 'row' ? 'Rows' : 'Columns'
    const hid = [...now].filter((i) => !then.has(i) && (!move || move.was(i) >= 0)), shown = [...then].filter((i) => !now.has(i))
    if (hid.length) out.push(`${word} hidden: ${lineNames(hid, axis)}`)
    if (shown.length) out.push(`${word} shown again: ${lineNames(shown, axis)}`)
  }
  // Rows hidden to the end of the sheet are kept as the first of them.
  const tail = a.hiddenFrom === undefined ? undefined : m.rows?.span(a.hiddenFrom, MAX_ROWS - 1)?.[0] ?? a.hiddenFrom
  if (tail !== b.hiddenFrom) out.push(b.hiddenFrom === undefined ? `Rows shown again: from ${tail! + 1} on` : `Rows hidden: from ${b.hiddenFrom + 1} on`)
  // ----- things on the sheet -----
  const objects = { ...at({ charts: a.charts, images: a.images, shapes: a.shapes }) }, refs = mapSheetRefs(a, follow)
  const place = <T extends { anchor: ObjectAnchor }>(list: readonly T[] | undefined, mapped?: readonly { anchor: unknown }[]): T[] => (list ?? []).map((x, i) => drawn({ ...x, ...(mapped ? { ...mapped[i], anchor: x.anchor } : {}) }))
  const title = (c: { name?: string; title?: string }) => ({ name: c.title || c.name, key: c.name?.toLowerCase() })
  out.push(
    ...things('Chart', numbered(place(objects.charts, refs.charts), title), numbered(place(b.charts), title)),
    ...things('Picture', numbered(place(objects.images, refs.images), (i) => ({ name: i.name })), numbered(place(b.images), (i) => ({ name: i.name }))),
    ...things('Shape', numbered(place(objects.shapes, refs.shapes), (s) => ({ name: s.name })), numbered(place(b.shapes), (s) => ({ name: s.name }))),
    ...things('Table', numbered(followed(at(a.tables), follow), (t) => ({ name: t.name })), numbered(b.tables, (t) => ({ name: t.name }))),
    ...things('PivotTable', numbered(at(a.pivots), (p) => ({ name: p.name })), numbered(b.pivots, (p) => ({ name: p.name }))),
    ...things('Scenario', numbered(at(a.scenarios), (s) => ({ name: s.name })), numbered(b.scenarios, (s) => ({ name: s.name })))
  )
  const group = (what: string, was: readonly unknown[] | undefined, now: readonly unknown[] | undefined): void => {
    const left = [...(now ?? [])], gone = (was ?? []).filter((x) => { const i = left.findIndex((y) => alike(x, y)); if (i >= 0) left.splice(i, 1); return i < 0 }), both = Math.min(gone.length, left.length)
    const parts = [[both, 'changed'], [left.length - both, 'added'], [gone.length - both, 'removed']].filter(([k]) => k as number > 0)
    if (parts.length) out.push(`${what}: ${parts.map(([k, w]) => `${k} ${w}`).join(', ')}`)
  }
  const order = <T extends { priority: number }>(list: readonly T[]): T[] => [...list].sort((x, y) => x.priority - y.priority)
  group('Conditional formatting rules', followed(at(order(a.conditionalFormats)), follow), order(b.conditionalFormats))
  group('Data validation rules', followed(at(a.dataValidations), follow), b.dataValidations)
  group('Sparklines', followed(at(a.sparklines), follow), b.sparklines)
  group('Merged cells', at(a.merges), b.merges)
  const cells = <T,>(what: string, was: ReadonlyMap<number, T>, now: ReadonlyMap<number, T>, address: (k: number) => CellAddress, facts: (v: T) => unknown): void => {
    const by = (map: ReadonlyMap<number, T>, move: boolean) => [...map].map(([k, v]) => ({ at: move ? at(address(k)) : address(k), v: facts(v) }))
    const x = by(was, true), y = by(now, false), key = (c: { at: CellAddress }) => `${c.at.row},${c.at.col}`, then = new Map(x.map((c) => [key(c), c])), is = new Map(y.map((c) => [key(c), c]))
    const added = y.filter((c) => !then.has(key(c))).length, gone = x.filter((c) => !is.has(key(c))).length, other = y.filter((c) => { const w = then.get(key(c)); return w && !alike(w.v, c.v) }).length
    const parts = [[other, 'changed'], [added, 'added'], [gone, 'removed']].filter(([k]) => k as number > 0)
    if (parts.length) out.push(`${what}: ${parts.map(([k, w]) => `${k} ${w}`).join(', ')}`)
  }
  cells('Comments and notes', o.comments, n.comments, keyToAddress, (c) => ({ text: c.text, done: c.done, replies: c.replies?.map((r) => r.text), visible: c.visible, fill: c.fill, rich: c.rich }))
  cells('Links', o.hyperlinks, n.hyperlinks, keyToAddress, (h) => ({ target: h.target, tooltip: h.tooltip }))
  // ----- settings of the sheet -----
  say(alike(filterOf(at(a.autoFilter), m), filterOf(b.autoFilter)) && alike(at(a.advancedFilter), b.advancedFilter), 'Filter changed')
  say(alike(outline(a.rowGroups, m.rows), outline(b.rowGroups)) && alike(outline(a.colGroups, m.cols), outline(b.colGroups)), 'Outline groups changed')
  const print = pageLines(at(a.print), m), page = PAGE.filter(([, keys]) => !keys.every((k) => alike(print?.[k] ?? PLAIN[k], b.print?.[k] ?? PLAIN[k]))).map(([name]) => name)
  if (page.length) out.push(`Page setup changed: ${page.join(', ')}`)
  const frozen = (n: number | undefined, move?: Moves['rows']) => (n && move ? (move.span(0, n - 1)?.[1] ?? -1) + 1 : n)
  say((alike(a.freeze, b.freeze) || alike({ rows: frozen(a.freeze?.rows, m.rows), cols: frozen(a.freeze?.cols, m.cols) }, b.freeze)) && alike(a.split && { ...a.split, to: undefined }, b.split && { ...b.split, to: undefined }), 'Frozen or split panes changed')
  say(!!a.showGridlines === !!b.showGridlines && !!a.showHeaders === !!b.showHeaders && !!a.rightToLeft === !!b.rightToLeft && !!a.hideOutline === !!b.hideOutline, 'View settings changed')
  say(alike(a.tabColor, b.tabColor), 'Tab color changed')
  if (!!a.hidden !== !!b.hidden) out.push(b.hidden ? 'Sheet hidden' : 'Sheet shown again')
  say(!!a.protection?.enabled === !!b.protection?.enabled && (!a.protection?.enabled || alike({ ...a.protection, password: !!a.protection.password }, { ...b.protection, password: !!b.protection?.password })) && alike(at(a.protectedRanges)?.map(({ name, ranges }) => ({ name, ranges })), b.protectedRanges?.map(({ name, ranges }) => ({ name, ranges }))), 'Protection changed')
  return short(out)
}
/** Which columns are filtered counts, and how; not what the rule found the last time. */
function filterOf(f: SheetProps['autoFilter'], m?: Moves): unknown {
  return f && { range: formatRange(f.range), columns: Object.fromEntries(Object.entries(f.columns).map(([c, v]) => [m?.cols ? m.cols.now(Number(c)) : c, v.dynamic ? { ...v, dynamic: { type: v.dynamic.type } } : v])) }
}
const outline = (list: SheetProps['rowGroups'], move?: Moves['rows']): unknown => list.flatMap((g) => { const s = move ? move.span(g.start, g.end) : [g.start, g.end]; return s ? [`${s[0]}-${s[1]}:${g.level}${g.collapsed ? '-' : ''}`] : [] }).sort()
function pageLines(p: SheetProps['print'], m: Moves): SheetProps['print'] {
  if (!p || (!m.rows && !m.cols)) return p
  const lines = (list: number[] | undefined, move: Moves['rows']) => (move ? list?.map((i) => move.now(i)).filter((i) => i >= 0) : list), span = (s: [number, number] | undefined, move: Moves['rows']) => (s && move ? move.span(...s) ?? undefined : s)
  return { ...p, rowBreaks: lines(p.rowBreaks, m.rows), colBreaks: lines(p.colBreaks, m.cols), printTitlesRows: span(p.printTitlesRows, m.rows), printTitlesCols: span(p.printTitlesCols, m.cols) }
}

export function bookSettings(old: Workbook, now: Workbook, paired: [Sheet | undefined, Sheet | undefined][]): string[] {
  const a = old.props, b = now.props, out: string[] = [], say = (same: boolean, text: string): void => { if (!same) out.push(text) }
  const both = new Map(paired.flatMap(([o, n]) => (o && n ? [[o, n] as const] : []))), then = old.sheets.filter((s) => both.has(s)).map((s) => both.get(s)!), is = now.sheets.filter((s) => then.includes(s))
  say(then.every((s, i) => s === is[i]), 'Order of the sheets changed')
  say(alike(a.theme, b.theme) && alike(a.defaultFont, b.defaultFont), 'Theme or default font changed')
  const normal = (p: typeof a) => p.cellStyles?.find((s) => s.builtinId === 0)?.style
  say(alike(normal(a), normal(b)), 'Normal style changed')
  say(a.defaultStyles?.table === b.defaultStyles?.table && a.defaultStyles?.pivot === b.defaultStyles?.pivot, 'Default table style changed')
  say(alike({ m: a.calcMode, i: a.iterativeCalc?.enabled }, { m: b.calcMode, i: b.iterativeCalc?.enabled }), 'Calculation options changed')
  say(!!a.protection?.structure === !!b.protection?.structure, 'Protection of the workbook changed')
  // The app names itself where a file needs an author.
  const who = (p: typeof a) => [p.title ?? '', p.author === 'Mythra Ledger' ? '' : p.author ?? '']
  say(alike(who(a), who(b)), 'Title or author changed')
  say(!!a.final === !!b.final, 'Marked as final')
  const named = (list: readonly { name: string }[] | undefined): Thing[] => numbered(list, (x) => ({ name: x.name }))
  out.push(...things('Query', named(a.queries), named(b.queries)), ...things('Saved action', named(a.actions), named(b.actions)), ...things('Table style', named(a.tableStyles), named(b.tableStyles)), ...things('Slicer', named(a.slicers), named(b.slicers)), ...things('Custom view', named(a.customViews?.map(({ name }) => ({ name }))), named(b.customViews?.map(({ name }) => ({ name })))))
  return short(out)
}
