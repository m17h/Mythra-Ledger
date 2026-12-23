/** Reads formatted texts out of string parts (runs in the import worker: keep it small). */
import { unprefixMain } from '../ooxml'
import { findClose, findTag, hasRuns } from '../fast/xmlText'

/** Shared strings with formatting inside the text: index -> content of <si>. */
export function richSharedStrings(xml: string): Map<number, string> {
  const out = new Map<number, string>()
  if (!hasRuns(xml)) return out
  const src = unprefixMain(xml)
  for (let i = findTag(src, 'si'), n = 0; i >= 0; n++) {
    const gt = src.indexOf('>', i)
    if (src.charCodeAt(gt - 1) === 47) { i = findTag(src, 'si', gt); continue }
    const close = findClose(src, 'si', gt + 1)
    if (close < 0) break
    const body = src.slice(gt + 1, close)
    if (hasRuns(body)) out.set(n, body)
    i = findTag(src, 'si', close)
  }
  return out
}
/** Content of an inline string's <is> without a prefix for the spreadsheet namespace. */
export const richInline = (xml: string): string => xml.replace(/<(\/?)(?!xml:)[\w.-]+:(?=(?:r|t|rPr|rPh|phoneticPr|b|i|u|strike|outline|shadow|condense|extend|sz|color|rFont|family|charset|scheme|vertAlign)\b)/g, '<$1')

