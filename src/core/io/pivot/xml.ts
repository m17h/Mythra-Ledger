/** Small shared pieces of reading and writing PivotTable parts. */
import type { CellValue, ErrorCode } from '../../model/types'
import { dateToSerial, serialToParts } from '../../model/dates'
import { unescapeXml } from '../ooxml'
import { attr, local, type El } from '../preserve/xml'
import { decodeXString } from '../strings'
import type { PivotAggregation, PivotShowAs } from '../../pivot/types'

export const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
export const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
export const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main'
export const PART_TYPES = {
  table: 'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml',
  cache: 'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml',
  records: 'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml'
}
/** ext elements: repeated labels, table options, extra Show Values As modes, slicer cache id. */
export const EXT = {
  field: '{2946ED86-A175-432a-8AC1-64E0C546D7DE}',
  table: '{962EF5D1-5CA2-4c93-8EF4-DBF5C05439D2}',
  data: '{E15A36E0-9728-4e99-A89B-3F7291B0FE68}',
  cache: '{725AE2AE-9491-48be-B2B4-4EB974FC3084}'
}

/** Decoded attribute text. */
export const str = (el: El | undefined, name: string): string | undefined => {
  const v = attr(el, name)
  return v === undefined ? undefined : decodeXString(unescapeXml(v))
}
export const num = (el: El | undefined, name: string): number | undefined => {
  const v = attr(el, name)
  return v === undefined || v === '' || !Number.isFinite(Number(v)) ? undefined : Number(v)
}
export const flag = (el: El | undefined, name: string, otherwise: boolean): boolean => {
  const v = attr(el, name)
  return v === undefined ? otherwise : v === '1' || v === 'true'
}

/** "2024-01-31T06:00:00" <-> date serial. */
export function isoToSerial(text: string): number | undefined {
  const m = /^(\d{4})-(\d\d)-(\d\d)(?:T(\d\d):(\d\d):(\d\d(?:\.\d+)?))?/.exec(text)
  if (!m) return undefined
  const day = m[1] === '1899' ? 0 : dateToSerial(Number(m[1]), Number(m[2]), Number(m[3]))
  return day + (m[4] ? (Number(m[4]) * 3600 + Number(m[5]) * 60 + Number(m[6])) / 86400 : 0)
}
export function serialToIso(serial: number): string {
  // Whole seconds, as Excel writes them.
  const p = serialToParts(Math.round(serial * 86400) / 86400)
  const two = (n: number) => String(n).padStart(2, '0')
  const date = serial < 1 ? '1899-12-30' : `${p.year}-${two(p.month)}-${two(p.day)}`
  return `${date}T${two(p.hour)}:${two(p.minute)}:${two(p.second)}`
}

/** A cache value element (<s v>, <n v>, <d v>, <b v>, <e v>, <m/>). */
export function cacheValue(el: El): CellValue {
  const v = str(el, 'v') ?? ''
  switch (local(el.name)) {
    case 's': return v
    case 'n': return Number(v)
    case 'd': return isoToSerial(v) ?? null
    case 'b': return v === '1' || v === 'true'
    case 'e': return { type: 'error', code: v as ErrorCode }
    default: return null
  }
}

/** Summary functions: name in the file, subtotal attribute, subtotal item type. */
export const AGGS: Record<PivotAggregation, { file: string; attr: string; item: string }> = {
  sum: { file: 'sum', attr: 'sumSubtotal', item: 'sum' },
  count: { file: 'count', attr: 'countASubtotal', item: 'countA' },
  average: { file: 'average', attr: 'avgSubtotal', item: 'avg' },
  max: { file: 'max', attr: 'maxSubtotal', item: 'max' },
  min: { file: 'min', attr: 'minSubtotal', item: 'min' },
  product: { file: 'product', attr: 'productSubtotal', item: 'product' },
  countNumbers: { file: 'countNums', attr: 'countSubtotal', item: 'count' },
  stdev: { file: 'stdDev', attr: 'stdDevSubtotal', item: 'stdDev' },
  stdevp: { file: 'stdDevp', attr: 'stdDevPSubtotal', item: 'stdDevP' },
  var: { file: 'var', attr: 'varSubtotal', item: 'var' },
  varp: { file: 'varp', attr: 'varPSubtotal', item: 'varP' }
}
export const AGG_NAMES = Object.keys(AGGS) as PivotAggregation[]

export const SHOW_AS: Record<PivotShowAs, { file?: string; ext?: string }> = {
  normal: {},
  difference: { file: 'difference' },
  percentOf: { file: 'percent' },
  percentDifference: { file: 'percentDiff' },
  runningTotal: { file: 'runTotal' },
  percentOfRowTotal: { file: 'percentOfRow' },
  percentOfColumnTotal: { file: 'percentOfCol' },
  percentOfGrandTotal: { file: 'percentOfTotal' },
  index: { file: 'index' },
  percentOfParentRowTotal: { ext: 'percentOfParentRow' },
  percentOfParentColumnTotal: { ext: 'percentOfParentCol' },
  percentOfParentTotal: { ext: 'percentOfParent' },
  percentRunningTotal: { ext: 'percentOfRunningTotal' },
  rankAscending: { ext: 'rankAscending' },
  rankDescending: { ext: 'rankDescending' }
}
export const PREVIOUS = 1048828
export const NEXT = 1048829
/** Field index of the Values field. */
export const VALUES = -2
export const VALUES_REF = '4294967294'
