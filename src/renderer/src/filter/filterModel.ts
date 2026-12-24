/** The value list and date tree of the filter menu: what is ticked, and the criterion that makes. Pure. */
import { inDateGroup, type FilterChoices } from '@core/commands/filterCriteria'
import { region } from '@core/locale/region'
import { dateToSerial } from '@core/model/dates'
import type { ColumnFilter, DateGroup } from '@core/model/types'

export type Day = FilterChoices['days'][number]
/** Items are ticked by key: "t:" + text, or "d:2024-2-9". */
export const textKey = (text: string): string => `t:${text}`
export const dayKey = (d: Day): string => `d:${d.year}-${d.month}-${d.day}`

export interface TreeNode {
  id: string
  label: string
  /** The days below (and including) this node. */
  keys: string[]
  children: TreeNode[]
}

export const allKeys = (c: FilterChoices): string[] => [...c.days.map(dayKey), ...c.values.map((v) => textKey(v.text))]

/** What is ticked when the menu opens: everything, unless the column has a list filter. */
export function checkedFrom(c: FilterChoices, current: ColumnFilter | undefined): Set<string> {
  if (!current?.values && !current?.dateGroups) return new Set(allKeys(c))
  const texts = new Set((current.values ?? []).map((v) => String(v ?? '')))
  const out = new Set<string>()
  for (const v of c.values) if (texts.has(v.text)) out.add(textKey(v.text))
  for (const d of c.days) if (texts.has(d.text) || inDateGroup(dateToSerial(d.year, d.month, d.day), current.dateGroups ?? [])) out.add(dayKey(d))
  return out
}

/** The criterion for the ticked items; undefined when everything is ticked. Whole years and months stay whole. */
export function filterFrom(c: FilterChoices, checked: ReadonlySet<string>): ColumnFilter | undefined {
  if (allKeys(c).every((k) => checked.has(k))) return undefined
  const values = c.values.filter((v) => checked.has(textKey(v.text))).map((v) => v.text)
  const dateGroups: DateGroup[] = []
  for (const year of dateTree(c.days)) {
    const y = Number(year.id)
    if (year.keys.every((k) => checked.has(k))) { dateGroups.push({ year: y }); continue }
    for (const month of year.children) {
      const m = Number(month.id.split('-')[1])
      if (month.keys.every((k) => checked.has(k))) dateGroups.push({ year: y, month: m })
      else for (const day of month.children) if (checked.has(day.keys[0])) dateGroups.push({ year: y, month: m, day: Number(day.id.split('-')[2]) })
    }
  }
  return { ...(values.length || !dateGroups.length ? { values } : {}), ...(dateGroups.length ? { dateGroups } : {}) }
}

/** Years, months and days, in the order the days are given. */
export function dateTree(days: readonly Day[]): TreeNode[] {
  const years: TreeNode[] = []
  for (const d of days) {
    const key = dayKey(d)
    let y = years[years.length - 1]
    if (y?.id !== String(d.year)) years.push((y = { id: String(d.year), label: String(d.year), keys: [], children: [] }))
    const monthId = `${d.year}-${d.month}`
    let m = y.children[y.children.length - 1]
    if (m?.id !== monthId) y.children.push((m = { id: monthId, label: region().months[d.month - 1], keys: [], children: [] }))
    m.children.push({ id: `${monthId}-${d.day}`, label: String(d.day).padStart(2, '0'), keys: [key], children: [] })
    m.keys.push(key)
    y.keys.push(key)
  }
  return years
}

/** The items a search finds: texts that contain it; days whose year, month name, day or shown text do. */
export function searchChoices(c: FilterChoices, search: string): FilterChoices {
  const q = search.trim().toLowerCase()
  if (!q) return c
  return {
    ...c,
    values: c.values.filter((v) => (v.shown ?? (v.text || '(Blanks)')).toLowerCase().includes(q)),
    days: c.days.filter((d) => String(d.year).includes(q) || region().months[d.month - 1].toLowerCase().includes(q) || String(d.day).padStart(2, '0') === q || d.text.toLowerCase().includes(q))
  }
}
