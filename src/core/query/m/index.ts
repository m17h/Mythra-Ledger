import { renameIn as rename } from './parse'
import { identifier } from './write'

export { fromM } from './read'
/** The M text of a query with another query's new name in it. */
export const renameIn = (m: string, from: string, to: string): string => rename(m, from, to, identifier)
export { identifier, NoM, quote, stepLabel, toM } from './write'
export { decodeXml, fillTarget, MASHUP_NS, queryId, readMashup, writeMashup, xml, type Mashup, type MashupQuery, type WrittenQuery } from './mashup'
