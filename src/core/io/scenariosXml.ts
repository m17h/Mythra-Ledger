/** <scenarios> of a worksheet, both ways. */
import { formatAddress, parseAddress } from '../model/address'
import { isError, type CellValue, type Scenario, type SheetProps } from '../model/types'
import { elements, escapeXml, unescapeXml } from './ooxml'
import { decodeXString, encodeXString } from './strings'

const text = (s: string) => escapeXml(encodeXString(s)).replace(/\n/g, '&#10;').replace(/\t/g, '&#9;').replace(/\r/g, '')
const val = (v: CellValue): string => (v === null ? '' : isError(v) ? v.code : typeof v === 'boolean' ? (v ? 'TRUE' : 'FALSE') : String(v))

export function scenariosXml(p: Pick<SheetProps, 'scenarios'>): string {
  if (!p.scenarios?.length) return ''
  const one = (s: Scenario) => `<scenario name="${text(s.name)}"${s.locked === false ? '' : ' locked="1"'}${s.hidden ? ' hidden="1"' : ''} count="${s.cells.length}"${s.user ? ` user="${text(s.user)}"` : ''}${s.comment ? ` comment="${text(s.comment)}"` : ''}>${s.cells.map((c) => `<inputCells r="${formatAddress(c)}" val="${text(val(c.value))}"/>`).join('')}</scenario>`
  return `<scenarios current="0" show="0">${p.scenarios.map(one).join('')}</scenarios>`
}

const on = (v: string | undefined) => v === '1' || v === 'true'

export function scenariosFrom(sheetXml: string): Scenario[] | undefined {
  if (!sheetXml.includes('<scenarios')) return undefined
  const attr = (v: string | undefined) => (v === undefined ? undefined : decodeXString(unescapeXml(v)))
  const list = elements(sheetXml, 'scenario').flatMap((e): Scenario[] => {
    const cells = elements(e.body, 'inputCells').flatMap((c) => {
      const at = parseAddress(c.attrs.r ?? '')
      if (!at || on(c.attrs.deleted)) return []
      const v = attr(c.attrs.val) ?? '', n = Number(v)
      return [{ row: at.row, col: at.col, value: v === '' ? null : v.trim() !== '' && Number.isFinite(n) ? n : v === 'TRUE' ? true : v === 'FALSE' ? false : v }]
    })
    const name = attr(e.attrs.name)
    if (!name || !cells.length) return []
    const comment = attr(e.attrs.comment), user = attr(e.attrs.user)
    return [{ name, cells, ...(on(e.attrs.locked) ? {} : { locked: false }), ...(on(e.attrs.hidden) ? { hidden: true } : {}), ...(comment ? { comment } : {}), ...(user ? { user } : {}) }]
  })
  return list.length ? list : undefined
}
