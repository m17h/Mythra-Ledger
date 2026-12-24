/**
 * Saved actions in files: a customXml part of our own namespace. Excel keeps such parts when it
 * saves, and nothing outside this app looks at them. The part is only data: every action in it is
 * checked when the file is opened (core/actions/validate.ts), and none runs by itself.
 */
import { parseActions } from '../actions/validate'
import type { Workbook } from '../model/workbook'
import { escapeXml } from './ooxml'
import { claimPart } from './preserve'
import { relKind } from './preserve/claims'
import { inflateRaw } from './preserve/parts'
import { parseEl, textOf } from './preserve/xml'
import type { QueryPackage } from './queriesXml'

export const ACTIONS_NS = 'urn:mythra-ledger:actions'
const VERSION = '1'
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
/** Larger parts are not ours: the app never writes that much (ACTION_LIMITS.total, escaped). */
const MAX_PART = 24_000_000

/** Take the actions of an opened file into the model. What is not valid is left out, and said when saving. */
export async function importActionsPart(wb: Workbook): Promise<void> {
  const p = wb.preserved
  for (const r of p ? [...p.book.rels] : []) {
    const part = relKind(r.type) === 'customXml' && r.part ? p!.parts.get(r.part) : undefined
    if (!part || part.size > MAX_PART) continue
    try {
      const xml = new TextDecoder().decode(await inflateRaw(part))
      if (!xml.slice(0, 1000).includes(`"${ACTIONS_NS}"`)) continue
      const root = parseEl(xml)
      // Made by a newer version: kept in the file as it is.
      if (root.name !== 'actions' || root.attrs.version !== VERSION) continue
      const { actions, bad } = parseActions(JSON.parse(textOf(root)))
      if (actions.length && !wb.props.actions) wb.props.actions = actions
      claimPart(wb, r.part!)
      if (bad.length) p!.lost.push({ kind: 'actions', message: 'Saved actions that are not valid', count: bad.length })
    } catch (e) { console.warn('The saved actions of the file could not be read:', e) }
  }
}

/** Write the actions of the workbook into a finished package. */
export function writeActions(wb: Workbook, p: Pick<QueryPackage, 'parts' | 'wbRels' | 'types'>): void {
  if (!wb.props.actions?.length) return
  const enc = new TextEncoder(), taken = new Set(p.parts.map((x) => x.name.toLowerCase()))
  let n = 1
  while (taken.has(`customxml/item${n}.xml`) || taken.has(`customxml/itemprops${n}.xml`)) n++
  // XML cannot hold these two, JSON can say them in another way (it already does for control characters).
  const json = JSON.stringify(wb.props.actions).replace(/[\ufffe\uffff]/g, (c) => `\\u${c.charCodeAt(0).toString(16)}`)
  const add = (name: string, xml: string) => p.parts.push({ name, data: enc.encode(xml) })
  add(`customXml/item${n}.xml`, `${HEAD}<actions xmlns="${ACTIONS_NS}" version="${VERSION}">${escapeXml(json)}</actions>`)
  add(`customXml/itemProps${n}.xml`, `<?xml version="1.0" encoding="UTF-8" standalone="no"?>\n<ds:datastoreItem ds:itemID="{4D4C4143-5449-4F4E-8000-${String(n).padStart(12, '0')}}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"><ds:schemaRefs><ds:schemaRef ds:uri="${ACTIONS_NS}"/></ds:schemaRefs></ds:datastoreItem>`)
  add(`customXml/_rels/item${n}.xml.rels`, `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/customXmlProps" Target="itemProps${n}.xml"/></Relationships>`)
  p.types.push(`<Override PartName="/customXml/itemProps${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.customXmlProperties+xml"/>`)
  p.wbRels.push({ id: 'rIdCellarActions', type: `${REL}/customXml`, target: `../customXml/item${n}.xml` })
}
