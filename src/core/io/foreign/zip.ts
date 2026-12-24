/** Reading parts of a zip file, with the limits of io/fast/zipReader. */
import { inflateEntry, readCentralDirectory } from '../fast/zipReader'

export interface Zip { has(name: string): boolean; names(): string[]; bytes(name: string): Promise<Uint8Array | undefined>; text(name: string): Promise<string> }
export function openZip(file: Uint8Array): Zip {
  const list = readCentralDirectory(file), lower = new Map([...list.keys()].map((n) => [n.toLowerCase(), n]))
  const find = (name: string) => list.get(name) ?? list.get(lower.get(name.toLowerCase()) ?? '')
  const bytes = async (name: string) => { const e = find(name); return e ? inflateEntry(file, e) : undefined }
  return { has: (n) => !!find(n), names: () => [...list.keys()], bytes, text: async (n) => new TextDecoder().decode(await bytes(n)) }
}
