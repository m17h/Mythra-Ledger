/**
 * An advanced filter applied in place, as Excel stores it: <sheetPr filterMode="1">, the hidden rows
 * and the sheet's built-in names _FilterDatabase (the list) and Criteria.
 */
import { formatAddress, parseSheetRange, quoteSheetName, type RangeAddress } from '../model/address'
import type { SheetProps } from '../model/types'
import type { Workbook } from '../model/workbook'
import { elements, escapeXml, unescapeXml } from './ooxml'

const absolute = (r: RangeAddress) => `${formatAddress(r.start, true, true)}:${formatAddress(r.end, true, true)}`

/** The built-in names of every sheet with an advanced filter. */
export function advancedFilterNames(wb: Workbook): string {
  return wb.sheets.map((s, i) => {
    const f = s.props.advancedFilter
    if (!f) return ''
    const ref = (r: RangeAddress) => escapeXml(`${quoteSheetName(s.name)}!${absolute(r)}`)
    return `<definedName name="_xlnm._FilterDatabase" localSheetId="${i}" hidden="1">${ref(f.range)}</definedName>${f.criteria ? `<definedName name="_xlnm.Criteria" localSheetId="${i}">${ref(f.criteria)}</definedName>` : ''}`
  }).join('')
}

export function withFilterMode(sheetXml: string): string {
  if (/<sheetPr\b/.test(sheetXml)) return sheetXml.replace(/<sheetPr\b(?![^>]*\bfilterMode=)/, '<sheetPr filterMode="1"')
  return sheetXml.replace(/(<worksheet\b[^>]*>)/, '$1<sheetPr filterMode="1"/>')
}

export function advancedFilterFrom(sheetXml: string, workbookXml: string, index: number): SheetProps['advancedFilter'] {
  if (!/<(?:[\w.-]+:)?sheetPr\b[^>]*\bfilterMode="(?:1|true)"/.test(sheetXml) || /<(?:[\w.-]+:)?autoFilter\b/.test(sheetXml)) return undefined
  const named = (name: string) => {
    const el = elements(workbookXml, 'definedName').find((n) => n.attrs.name === name && Number(n.attrs.localSheetId) === index)
    return el && parseSheetRange(unescapeXml(el.body).replace(/\$/g, ''))?.range
  }
  const range = named('_xlnm._FilterDatabase')
  const criteria = named('_xlnm.Criteria')
  // A table's filter sets filterMode as well; its list is then the table's.
  return range ? { range, ...(criteria ? { criteria } : {}) } : undefined
}
