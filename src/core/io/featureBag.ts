/**
 * xl/featurePropertyBag: how a cell format says "show TRUE and FALSE as a checkbox". An <xf> names
 * an entry of the part's list of complements; that one leads over a set of controls to the control
 * of cells, whose type is Checkbox. Written here in the form Excel has it.
 */
import { elementsOf, local, parseEl, serialize, textOf, type El } from './preserve/xml'

const NS = 'http://schemas.microsoft.com/office/spreadsheetml/2022/featurepropertybag'
export const BAG_PART = 'xl/featurePropertyBag/featurePropertyBag.xml'
export const BAG_TYPE = 'application/vnd.ms-excel.featurepropertybag+xml'
export const BAG_REL = 'http://schemas.microsoft.com/office/2022/11/relationships/FeaturePropertyBag'
export const XF_EXT = '{C7286773-470A-42A8-94C5-96B5CB345126}'
/** What an <xf> says to be complement `i`. */
export const xfComplement = (i: number): string => `<ext uri="${XF_EXT}" xmlns:xfpb="${NS}"><xfpb:xfComplement i="${i}"/></ext>`
const chain = (at: number): string => `<bag type="Checkbox"/><bag type="XFControls"><bagId k="CellControl">${at}</bagId></bag><bag type="XFComplement"><bagId k="XFControls">${at + 1}</bagId></bag>`
const list = (id: number): string => `<bag type="XFComplements" extRef="XFComplementsMapperExtRef"><a k="MappedFeaturePropertyBags"><bagId>${id}</bagId></a></bag>`
export const BAG_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<FeaturePropertyBags xmlns="${NS}">${chain(0)}${list(2)}</FeaturePropertyBags>`

export interface FeatureBag {
  /** Number of complements, and the one that means a checkbox and nothing else. */
  count: number
  checkbox?: number
  /** The part holds only what this app writes. */
  plain: boolean
}
const mapped = (bags: El[]): El | undefined => bags.filter((b) => b.attrs.type === 'XFComplements').flatMap(elementsOf).find((e) => local(e.name) === 'a' && e.attrs.k === 'MappedFeaturePropertyBags')

export function readBag(xml: string): FeatureBag | undefined {
  if (!xml) return undefined
  try {
    const bags = elementsOf(parseEl(xml)), ids = elementsOf(mapped(bags))
    /** The bag that the only entry `k` of a bag of type `type` points at. */
    const only = (b: El | undefined, type: string, k: string): El | undefined => {
      const kids = b?.attrs.type === type ? elementsOf(b) : []
      return kids.length === 1 && kids[0].attrs.k === k ? bags[Number(textOf(kids[0]))] : undefined
    }
    const at = ids.findIndex((e) => only(only(bags[Number(textOf(e))], 'XFComplement', 'XFControls'), 'XFControls', 'CellControl')?.attrs.type === 'Checkbox')
    return { count: ids.length, ...(at < 0 ? {} : { checkbox: at }), plain: at === 0 && ids.length === 1 && bags.length === 4 }
  } catch { return undefined }
}

/** The part with a complement for checkboxes behind those it has. */
export function addCheckbox(xml: string): string {
  const root = parseEl(xml), bags = elementsOf(root), at = bags.length, to = mapped(bags)
  const add = (text: string) => root.kids.push(...elementsOf(parseEl(`<x>${text}</x>`)))
  add(chain(at))
  if (to) to.kids.push({ name: 'bagId', attrs: {}, kids: [String(at + 2)] })
  else add(list(at + 2))
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${serialize(root)}`
}
