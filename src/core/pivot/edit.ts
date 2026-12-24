/** Changes to a PivotTable definition as patches for updatePivot: groups, calculations, item states. */
import { calcFieldNames } from './compute'
import { orderedItems, pivotFieldNames, PivotFields, sameName, visibleItems, type PivotFieldData, type PivotSource } from './fields'
import { compilePivotFormula } from './formula'
import { automaticDateUnits, dateGroupName, DATE_UNITS, groupValues } from './groups'
import { isDateFormat } from '../format'
import { PivotError } from './items'
import type { PivotAxisField, PivotCalcField, PivotCalcItem, PivotDateUnit, PivotDef, PivotGroupField } from './types'

type Patch = Partial<PivotDef>
type Areas = Pick<PivotDef, 'rows' | 'cols' | 'filters'>

export interface PivotGroupSpec {
  /** Dates: one field per unit. */
  units?: PivotDateUnit[]
  /** Numbers (and days): size of a group. */
  step?: number
  start?: number
  end?: number
}

const groupOf = (def: PivotDef, field: string): PivotGroupField | undefined => def.groups?.find((g) => sameName(g.name, field))
/** The field that was grouped to make `field` (itself when it is no group). */
export function groupBase(def: PivotDef, field: string): string {
  const g = groupOf(def, field)
  return g && !sameName(g.base, g.name) ? groupBase(def, g.base) : field
}
/** Groups made from `base`, directly or through other groups. */
const groupsUnder = (def: PivotDef, base: string) => (def.groups ?? []).filter((g) => sameName(groupBase(def, g.name), base))

/** Values a grouping of this field would be made of: 'date', 'number' or 'text' (manual groups only). */
export function groupKind(def: PivotDef, source: PivotSource, field: string): 'date' | 'number' | 'text' {
  const base = groupBase(def, field)
  const i = source.headers.findIndex((h) => sameName(h, base))
  if (i < 0) return 'text'
  const f = new PivotFields({}, source).column(i)
  const values = f.items.map((x) => x.value).filter((v) => v !== null)
  if (!values.length || values.some((v) => typeof v !== 'number')) return 'text'
  return isDateFormat(f.format) ? 'date' : 'number'
}

/** Drop the fields `gone` from the report; the first one's place goes to `put`. */
function replaceFields(def: Areas, gone: string[], put: PivotAxisField[]): Patch {
  const is = (f: { field: string }) => gone.some((g) => sameName(g, f.field))
  const out: Patch = {}
  let placed = !put.length
  for (const area of ['rows', 'cols', 'filters'] as const) {
    const at = def[area].findIndex(is)
    if (at < 0) continue
    const list = def[area].filter((f) => !is(f)) as PivotAxisField[]
    if (!placed) { list.splice(def[area].slice(0, at).filter((f) => !is(f)).length, 0, ...put); placed = true }
    out[area] = list as never
  }
  return out
}

/** Group Field: dates by units, numbers by steps. Replaces an earlier grouping of the same field. */
export function groupField(def: PivotDef, source: PivotSource, field: string, spec: PivotGroupSpec): Patch {
  const base = groupBase(def, field)
  const kind = groupKind(def, source, base)
  const old = groupsUnder(def, base)
  const others = (def.groups ?? []).filter((g) => !old.includes(g))
  const limits = { ...(spec.start === undefined ? {} : { start: spec.start }), ...(spec.end === undefined ? {} : { end: spec.end }) }
  let made: PivotGroupField[]
  if (spec.units?.length) {
    if (kind === 'text') throw new PivotError('Cannot group that selection: the field holds values that are not dates.')
    const units = DATE_UNITS.filter((u) => spec.units!.includes(u))
    if (!units.length) throw new PivotError('Choose at least one unit to group by.')
    const step = units.length === 1 && units[0] === 'days' && spec.step && spec.step > 1 ? { step: Math.round(spec.step) } : {}
    made = units.map((by) => ({ name: dateGroupName(by, base), base, by, ...limits, ...step }))
  } else {
    if (kind === 'text') throw new PivotError('Cannot group that selection: the field holds values that are not numbers.')
    if (!spec.step || !(spec.step > 0)) throw new PivotError('Enter a number greater than 0 for “By”.')
    made = [{ name: base, base, by: 'number', step: spec.step, ...limits }]
  }
  // Fails now, with a message, rather than while the report is written.
  const values = source.rows.map((r) => r[source.headers.findIndex((h) => sameName(h, base))] ?? null)
  for (const g of made) groupValues(g as Exclude<PivotGroupField, { by: 'items' }>, values)
  const inUse = [...def.rows, ...def.cols, ...def.filters].some((f) => sameName(groupBase(def, f.field), base))
  const fields = made.slice().reverse().map((g): PivotAxisField => ({ field: g.name }))
  return { groups: [...others, ...made], ...(inUse ? replaceFields(def, [base, ...old.map((g) => g.name)], fields) : {}) }
}

/** What Excel does when a date field is dropped into Rows or Columns: groups it, collapsed to the largest unit. */
export function autoGroup(def: PivotDef, source: PivotSource, field: string): Patch | null {
  if (groupOf(def, field) || groupsUnder(def, field).length || groupKind(def, source, field) !== 'date') return null
  const at = source.headers.findIndex((h) => sameName(h, field))
  const base = source.headers[at]
  const units = automaticDateUnits(source.rows.map((r) => r[at] ?? null)).filter((u) => u !== 'days')
  if (!units.length) return null
  const made = units.map((by): PivotGroupField => ({ name: dateGroupName(by, base), base, by }))
  const groups = [...(def.groups ?? []), ...made]
  const fields = new PivotFields({ groups }, source)
  const closed = made.slice().reverse().map((g): PivotAxisField => ({ field: g.name, collapsed: fields.get(g.name).items.map((x) => x.label) }))
  const where = (['rows', 'cols'] as const).find((a) => def[a].some((f) => sameName(f.field, field)))
  const own = where && def[where].find((f) => sameName(f.field, field))
  return { groups, ...(own ? replaceFields(def, [field], [...closed, own]) : {}) }
}

/** Ungroup: the field shows its own items again. With `items`, only those manual groups are taken apart. */
export function ungroupField(def: PivotDef, field: string, items?: string[]): Patch {
  const g = groupOf(def, field)
  const own = g ? undefined : (def.groups ?? []).filter((x) => sameName(x.base, field)).at(-1)
  const target = g ?? own
  if (!target) throw new PivotError(`“${field}” is not grouped.`)
  if (target.by === 'items' && items?.length) {
    const groups = target.groups.filter((x) => !items.some((i) => sameName(i, x.name)))
    if (groups.length === target.groups.length) throw new PivotError('Select a group to take apart.')
    if (groups.length) return { groups: def.groups!.map((x) => (x === target ? { ...target, groups } : x)) }
  }
  const base = target.by === 'items' ? target.base : groupBase(def, target.name)
  // Units of one date belong together; groups made of this one go with it.
  const gone = target.by === 'items'
    ? def.groups!.filter((x) => { for (let y: PivotGroupField | undefined = x; y; y = sameName(y.base, y.name) ? undefined : groupOf(def, y.base)) if (y === target) return true; return false })
    : groupsUnder(def, base)
  const names = gone.map((x) => x.name).filter((n) => !sameName(n, base))
  const present = [...def.rows, ...def.cols, ...def.filters].some((f) => sameName(f.field, base))
  return { groups: def.groups!.filter((x) => !gone.includes(x)), ...replaceFields(def, names, present ? [] : [{ field: base }]) }
}

/** Group Selection: put items of a field into a new group (a new field above it the first time). */
export function groupItems(def: PivotDef, source: PivotSource, field: string, labels: string[], name?: string): Patch {
  const fields = new PivotFields(def, source)
  const data = fields.get(field)
  const items = labels.map((l) => data.items.find((x) => sameName(x.label, l))).filter((x) => !!x).map((x) => x!.label)
  if (items.length < 1) throw new PivotError('Select the items to group.')
  const old = (def.groups ?? []).find((g) => g.by === 'items' && sameName(g.base, field))
  const names = new Set([...pivotFieldNames(def, source)].map((n) => n.toLowerCase()))
  const used = new Set([...data.items.map((x) => x.label.toLowerCase()), ...(old?.by === 'items' ? old.groups.map((x) => x.name.toLowerCase()) : [])])
  if (name !== undefined && used.has(name.toLowerCase())) throw new PivotError(`“${name}” is already the name of an item.`)
  let own = name
  for (let i = 1; own === undefined; i++) if (!used.has(`group${i}`)) own = `Group${i}`
  const taken = new Set(items.map((x) => x.toLowerCase()))
  if (old && old.by === 'items') {
    const rest = old.groups.map((x) => ({ ...x, items: x.items.filter((i) => !taken.has(i.toLowerCase())) })).filter((x) => x.items.length)
    return { groups: def.groups!.map((g) => (g === old ? { ...old, groups: [...rest, { name: own!, items }] } : g)) }
  }
  const root = groupBase(def, field)
  let made = ''
  for (let i = 2; !made; i++) if (!names.has(`${root}${i}`.toLowerCase())) made = `${root}${i}`
  const patch: Patch = { groups: [...(def.groups ?? []), { name: made, base: data.name, by: 'items', groups: [{ name: own!, items }] }] }
  for (const area of ['rows', 'cols'] as const) {
    const at = def[area].findIndex((f) => sameName(f.field, field))
    if (at >= 0) patch[area] = [...def[area].slice(0, at), { field: made }, ...def[area].slice(at)]
  }
  return patch
}

const checkName = (def: PivotDef, source: PivotSource, name: string, except?: string): string => {
  const n = name.trim()
  if (!n) throw new PivotError('Type a name.')
  if (!(except !== undefined && sameName(n, except)) && pivotFieldNames(def, source).some((x) => sameName(x, n))) throw new PivotError(`A PivotTable field named “${n}” already exists.`)
  return n
}
const checkFormula = (f: string): string => {
  const text = f.trim().replace(/^=/, '').trim()
  if (!text) throw new PivotError('Type a formula.')
  return text
}

/** Add or change a calculated field. `was`: the present name of the one to change. */
export function setCalcField(def: PivotDef, source: PivotSource, field: PivotCalcField, was?: string): Patch {
  const name = checkName(def, source, field.name, was)
  const formula = checkFormula(field.formula)
  const list = def.calcFields ?? []
  const next = was !== undefined ? list.map((c) => (sameName(c.name, was) ? { name, formula } : c)) : [...list, { name, formula }]
  compilePivotFormula(formula, calcFieldNames({ calcFields: next }, source, name))
  const patch: Patch = { calcFields: next }
  if (was !== undefined && was !== name) patch.values = def.values.map((v) => (sameName(v.field, was) ? { ...v, field: name } : v))
  return patch
}
export function removeCalcField(def: PivotDef, name: string): Patch {
  const calcFields = (def.calcFields ?? []).filter((c) => !sameName(c.name, name))
  return { calcFields, values: def.values.filter((v) => !sameName(v.field, name)) }
}

/** Add or change a calculated item of a field. */
export function setCalcItem(def: PivotDef, source: PivotSource, item: PivotCalcItem, was?: string): Patch {
  const formula = checkFormula(item.formula)
  const name = item.name.trim()
  if (!name) throw new PivotError('Type a name.')
  if (def.filters.some((f) => sameName(f.field, item.field))) throw new PivotError('Calculated items cannot be added to a report filter field. Move the field to Rows or Columns first.')
  if (groupOf(def, item.field) || (def.groups ?? []).some((g) => sameName(g.base, item.field))) throw new PivotError('Calculated items cannot be added to a grouped field. Ungroup the field first.')
  const others = (def.calcItems ?? []).filter((c) => !(was !== undefined && sameName(c.field, item.field) && sameName(c.name, was)))
  const data = new PivotFields({ groups: def.groups, calcItems: others }, source).get(item.field)
  if (data.items.some((x) => sameName(x.label, name))) throw new PivotError(`“${name}” is already an item of ${data.name}.`)
  compilePivotFormula(formula, data.items.map((x) => x.label), data.name)
  const made = { field: data.name, name, formula }
  const list = def.calcItems ?? []
  const at = was === undefined ? -1 : list.findIndex((c) => sameName(c.field, item.field) && sameName(c.name, was))
  return { calcItems: at < 0 ? [...list, made] : list.map((c, i) => (i === at ? made : c)) }
}
export const removeCalcItem = (def: PivotDef, field: string, name: string): Patch => ({ calcItems: (def.calcItems ?? []).filter((c) => !(sameName(c.field, field) && sameName(c.name, name))) })

/** Change the settings of one row or column field. */
export function patchAxisField(def: PivotDef, field: string, patch: Partial<PivotAxisField>): Patch {
  const area = (['rows', 'cols'] as const).find((a) => def[a].some((f) => sameName(f.field, field)))
  if (!area) throw new PivotError(`“${field}” is not a row or column field of this PivotTable.`)
  return {
    [area]: def[area].map((f) => {
      if (!sameName(f.field, field)) return f
      const next = { ...f, ...patch } as unknown as Record<string, unknown>
      for (const k of Object.keys(next)) if (next[k] === undefined) delete next[k]
      return next as unknown as PivotAxisField
    })
  } as Patch
}
const axisField = (def: PivotDef, field: string) => [...def.rows, ...def.cols].find((f) => sameName(f.field, field))

/** Expand or collapse one item (label), or with no label the whole field. */
export function expandItems(def: PivotDef, source: PivotSource | null, field: string, open: boolean, label?: string): Patch {
  const f = axisField(def, field)
  if (label !== undefined) {
    const rest = (f?.collapsed ?? []).filter((x) => !sameName(x, label))
    return patchAxisField(def, field, { collapsed: open ? (rest.length ? rest : undefined) : [...rest, label] })
  }
  return patchAxisField(def, field, { collapsed: open || !source ? undefined : new PivotFields(def, source).get(field).items.map((x) => x.label) })
}

/** Move an item to another place among the items of its field (manual order from then on). */
export function moveItem(def: PivotDef, source: PivotSource, field: string, label: string, to: 'up' | 'down' | 'first' | 'last' | { before: string } | { after: string }): Patch {
  const f = axisField(def, field)
  if (!f) throw new PivotError(`“${field}” is not a row or column field of this PivotTable.`)
  const data = new PivotFields(def, source).get(field)
  const all = orderedItems(data, f, true).map((i) => data.items[i].label)
  const visible = visibleItems(data, f)
  const seen = all.filter((l) => visible[data.byLabel.get(l.toLowerCase())!])
  const at = all.findIndex((x) => sameName(x, label))
  if (at < 0) throw new PivotError(`“${label}” is not an item of ${data.name}.`)
  // Hidden items are stepped over, not onto.
  const near = seen.findIndex((x) => sameName(x, label))
  let target: { before: string } | { after: string } | null
  if (to === 'up') target = near > 0 ? { before: seen[near - 1] } : null
  else if (to === 'down') target = near >= 0 && near < seen.length - 1 ? { after: seen[near + 1] } : null
  else if (to === 'first') target = { before: all[0] }
  else if (to === 'last') target = { after: all[all.length - 1] }
  else target = to
  const [own] = all.splice(at, 1)
  const anchor = target && ('before' in target ? target.before : target.after)
  let place = anchor === null || sameName(anchor, own) ? at : all.findIndex((x) => sameName(x, anchor))
  if (place < 0) throw new PivotError(`“${anchor}” is not an item of ${data.name}.`)
  if (target && 'after' in target && !sameName(anchor!, own)) place++
  all.splice(place, 0, own)
  return patchAxisField(def, field, { order: all, sort: undefined, sortByValue: undefined })
}

/** Rename an item as shown in the report; typing its own name undoes that. */
export function renameItem(def: PivotDef, source: PivotSource, field: string, label: string, text: string): Patch {
  const f = axisField(def, field)
  const data: PivotFieldData = new PivotFields(def, source).get(field)
  const t = text.trim()
  if (!t) throw new PivotError('An item name cannot be empty.')
  const taken = data.items.some((x) => !sameName(x.label, label) && sameName(f?.captions?.[x.label] ?? x.label, t))
  if (taken) throw new PivotError(`“${t}” is already the name of an item of ${data.name}.`)
  const { [label]: _old, ...rest } = f?.captions ?? {}
  const captions = t === label ? rest : { ...rest, [label]: t }
  return patchAxisField(def, field, { captions: Object.keys(captions).length ? captions : undefined })
}

/** Remove every filter: hidden items, label, value and report filters. */
export function clearFilters(def: PivotDef, field?: string): Patch {
  const mine = (f: { field: string }) => field === undefined || sameName(f.field, field)
  const open = (f: PivotAxisField): PivotAxisField => { if (!mine(f)) return f; const { hidden: _h, labelFilter: _l, valueFilter: _v, ...rest } = f; return rest }
  const off = def.offReport?.filter((f) => !mine(f))
  return { rows: def.rows.map(open), cols: def.cols.map(open), filters: def.filters.map((f) => { if (!mine(f)) return f; const { selected: _s, ...rest } = f; return rest }), ...(def.offReport ? { offReport: off?.length ? off : undefined } : {}) }
}

/** Hide items, or with `only` everything else (Filter › Keep Only Selected Items). */
export function hideItems(def: PivotDef, source: PivotSource, field: string, labels: string[], only: boolean): Patch {
  const f = axisField(def, field)
  const data = new PivotFields(def, source).get(field)
  const named = (l: string) => labels.some((x) => sameName(x, l))
  const hidden = only
    ? data.items.map((x) => x.label).filter((l) => !named(l))
    : [...(f?.hidden ?? []).filter((l) => !named(l)), ...labels]
  if (data.items.every((x) => hidden.some((h) => sameName(h, x.label)))) throw new PivotError('At least one item must stay visible.')
  return patchAxisField(def, field, { hidden: hidden.length ? hidden : undefined })
}

/** Name a value field; field names of the data are taken. */
export function renameValue(def: PivotDef, source: PivotSource, index: number, text: string): Patch {
  const t = text.trimEnd() === text ? text.trim() : text
  if (!t.trim()) throw new PivotError('Type a name.')
  if (pivotFieldNames(def, source).some((n) => sameName(n, t)) || def.values.some((v, i) => i !== index && sameName(v.name ?? '', t))) throw new PivotError('PivotTable field name already exists.')
  return { values: def.values.map((v, i) => (i === index ? { ...v, name: t } : v)) }
}
