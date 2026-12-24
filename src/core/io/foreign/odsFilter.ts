/** The filter of a list in an OpenDocument file as Excel's AutoFilter. */
import { attrs, rectText, type Rect } from './package'
import { kid, kids, type XmlNode } from './pull'

interface Condition { field: number; operator: string; values: string[] }
const OPS: Record<string, string | undefined> = { '=': 'equal', '!=': 'notEqual', '<': 'lessThan', '<=': 'lessThanOrEqual', '>': 'greaterThan', '>=': 'greaterThanOrEqual' }
const wild = (s: string): string => s.replace(/[*?~]/g, '~$&')

function column(list: Condition[], any: boolean): string | undefined {
  const [first] = list
  if (/^(top|bottom) (values|percent)$/.test(first.operator)) return `<top10${attrs({ top: first.operator.startsWith('top') ? undefined : '0', percent: first.operator.endsWith('percent'), val: Math.max(1, Math.min(500, Math.trunc(Number(first.values[0])) || 10)) })}/>`
  if (list.every((c) => c.operator === '=') && (any || list.length === 1)) return `<filters>${list.flatMap((c) => c.values).map((v) => `<filter${attrs({ val: v })}/>`).join('')}</filters>`
  if (list.length === 1 && first.operator === 'empty') return '<filters blank="1"/>'
  const custom = list.slice(0, 2).map((c) => {
    const v = c.values[0] ?? '', w = wild(v)
    const [operator, val] = c.operator === 'empty' ? ['equal', ''] : c.operator === '!empty' ? ['notEqual', ' '] : c.operator === 'contains' ? ['equal', `*${w}*`] : c.operator === '!contains' ? ['notEqual', `*${w}*`] : c.operator === 'begins' || c.operator === 'begins-with' ? ['equal', `${w}*`] : c.operator === 'ends' || c.operator === 'ends-with' ? ['equal', `*${w}`] : c.operator === '!begins' ? ['notEqual', `${w}*`] : c.operator === '!ends' ? ['notEqual', `*${w}`] : [OPS[c.operator], v]
    return operator && `<customFilter${attrs({ operator: operator === 'equal' ? undefined : operator, val })}/>`
  })
  return custom.every(Boolean) ? `<customFilters${attrs({ and: !any && custom.length > 1 })}>${custom.join('')}</customFilters>` : undefined
}

export function odsFilter(range: Rect, filter: XmlNode | undefined): string {
  const columns = new Map<number, { list: Condition[]; any: boolean }>()
  const take = (n: XmlNode, any: boolean): void => {
    for (const k of kids(n)) {
      if (k.name === 'table:filter-and') take(k, false)
      else if (k.name === 'table:filter-or') take(k, true)
      else if (k.name === 'table:filter-condition') {
        const field = Number(k.a['table:field-number']), items = kids(k, 'table:filter-set-item').map((i) => i.a['table:value'] ?? '')
        if (!Number.isInteger(field) || field < 0 || field > range.c2 - range.c1) continue
        const c: Condition = { field, operator: k.a['table:operator'] ?? '=', values: items.length ? items : [k.a['table:value'] ?? ''] }, col = columns.get(field)
        if (col) col.list.push(c); else columns.set(field, { list: [c], any })
      }
    }
  }
  if (filter && !kid(filter, 'table:filter-or')?.kids.some((k) => typeof k !== 'string' && k.name === 'table:filter-and')) take(filter, true)
  const xml = [...columns].sort((a, b) => a[0] - b[0]).map(([field, c]) => { const body = column(c.list, c.any); return body ? `<filterColumn${attrs({ colId: String(field) })}>${body}</filterColumn>` : '' }).join('')
  return xml ? `<autoFilter ref="${rectText(range)}">${xml}</autoFilter>` : `<autoFilter ref="${rectText(range)}"/>`
}
