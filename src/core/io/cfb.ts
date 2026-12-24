/**
 * Compound files (MS-CFB): the container of .xls workbooks and of encrypted OOXML packages.
 * The reader takes untrusted input: every offset is checked, chains cannot loop, and no more than
 * the file's own size is ever copied. The writer makes version 3 files.
 */
const MAGIC = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]
const FREE = 0xffffffff, END = 0xfffffffe, FATSECT = 0xfffffffd, DIFSECT = 0xfffffffc, NONE = 0xffffffff
const MINI = 64, CUTOFF = 4096

export class CfbError extends Error {}
export const isCfb = (b: Uint8Array): boolean => b.length >= 512 && MAGIC.every((x, i) => b[i] === x)

interface Entry { name: string; type: number; left: number; right: number; child: number; start: number; size: number }

export class Cfb {
  private entries = new Map<string, Entry>()
  private view: DataView
  private fat: Uint32Array
  private miniFat = new Uint32Array(0)
  private mini: Uint8Array = new Uint8Array(0)
  private shift: number

  constructor(private bytes: Uint8Array) {
    if (!isCfb(bytes)) throw new CfbError('Not a compound file')
    const v = (this.view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength))
    this.shift = v.getUint16(30, true)
    if (this.shift !== 9 && this.shift !== 12) throw new CfbError('Damaged compound file')
    const per = this.size / 4, sectors = this.sectorCount
    // FAT: 109 sectors listed in the header, the rest through the DIFAT chain.
    const fatSectors: number[] = []
    for (let i = 0; i < 109; i++) { const s = v.getUint32(76 + i * 4, true); if (s < sectors) fatSectors.push(s) }
    const seen = new Set<number>()
    for (let s = v.getUint32(68, true); s < sectors && !seen.has(s);) {
      seen.add(s)
      const at = this.offset(s)
      if (at + this.size > bytes.length) break
      for (let i = 0; i < per - 1; i++) { const f = v.getUint32(at + i * 4, true); if (f < sectors) fatSectors.push(f) }
      s = v.getUint32(at + (per - 1) * 4, true)
    }
    this.fat = this.table(fatSectors.slice(0, Math.ceil(sectors / per) + 1))
    const dir = this.chain(v.getUint32(48, true), Infinity)
    this.readDirectory(dir)
    const root = this.entries.get('')
    if (!root) throw new CfbError('Damaged compound file')
    this.mini = this.chain(root.start, root.size)
    const miniFat = this.chain(v.getUint32(60, true), v.getUint32(64, true) * this.size)
    this.miniFat = new Uint32Array(miniFat.length >> 2)
    const mv = new DataView(miniFat.buffer, miniFat.byteOffset, miniFat.byteLength)
    for (let i = 0; i < this.miniFat.length; i++) this.miniFat[i] = mv.getUint32(i * 4, true)
  }
  private get size(): number { return 1 << this.shift }
  private get sectorCount(): number { return Math.max(0, Math.ceil(this.bytes.length / this.size) - 1) }
  private offset(sector: number): number { return (sector + 1) * this.size }
  private table(sectors: number[]): Uint32Array {
    const per = this.size / 4, out = new Uint32Array(sectors.length * per).fill(FREE)
    sectors.forEach((s, k) => { const at = this.offset(s); for (let i = 0; i < per && at + i * 4 + 4 <= this.bytes.length; i++) out[k * per + i] = this.view.getUint32(at + i * 4, true) })
    return out
  }
  /** Bytes of a sector chain, as many as there are (a truncated file gives a shorter stream). */
  private chain(start: number, want: number): Uint8Array {
    const parts: Uint8Array[] = [], max = this.sectorCount
    let total = 0, count = 0
    for (let s = start; s < max && total < want && count++ <= max; s = s < this.fat.length ? this.fat[s] : END) {
      const at = this.offset(s), part = this.bytes.subarray(at, Math.min(at + this.size, this.bytes.length))
      parts.push(part)
      total += part.length
    }
    return join(parts, Math.min(total, want))
  }
  private miniChain(start: number, want: number): Uint8Array {
    const parts: Uint8Array[] = [], max = this.miniFat.length
    let total = 0, count = 0
    for (let s = start; s < max && total < want && count++ <= max; s = this.miniFat[s]) {
      const part = this.mini.subarray(s * MINI, (s + 1) * MINI)
      if (!part.length) break
      parts.push(part)
      total += part.length
    }
    return join(parts, Math.min(total, want))
  }
  private readDirectory(dir: Uint8Array): void {
    const v = new DataView(dir.buffer, dir.byteOffset, dir.byteLength), all: Entry[] = []
    for (let at = 0; at + 128 <= dir.length; at += 128) {
      const n = Math.min(64, v.getUint16(at + 64, true))
      let name = ''
      for (let i = 0; i + 2 < n; i += 2) name += String.fromCharCode(v.getUint16(at + i, true))
      all.push({ name, type: dir[at + 66], left: v.getUint32(at + 68, true), right: v.getUint32(at + 72, true), child: v.getUint32(at + 76, true), start: v.getUint32(at + 116, true), size: v.getUint32(at + 120, true) })
    }
    if (all[0]?.type !== 5) throw new CfbError('Damaged compound file')
    this.entries.set('', all[0])
    const seen = new Set<number>([0]), stack: [number, string][] = [[all[0].child, '']]
    while (stack.length) {
      const [i, path] = stack.pop()!
      const e = all[i]
      if (!e || seen.has(i)) continue
      seen.add(i)
      stack.push([e.left, path], [e.right, path])
      if (e.type === 1) stack.push([e.child, path + e.name + '/'])
      if (e.type === 2) this.entries.set((path + e.name).toLowerCase(), e)
    }
  }
  /** Stream paths, lower case. */
  names(): string[] { return [...this.entries.keys()].filter(Boolean) }
  has(path: string): boolean { return this.entries.has(path.toLowerCase()) }
  stream(path: string): Uint8Array | undefined {
    const e = path ? this.entries.get(path.toLowerCase()) : undefined
    if (!e) return undefined
    return e.size < CUTOFF ? this.miniChain(e.start, e.size) : this.chain(e.start, e.size)
  }
}

function join(parts: Uint8Array[], size: number): Uint8Array {
  if (parts.length === 1) return parts[0].subarray(0, size)
  const out = new Uint8Array(size)
  let at = 0
  for (const p of parts) {
    const part = p.length > size - at ? p.subarray(0, size - at) : p
    out.set(part, at)
    at += part.length
  }
  return out
}

// ----- writing ---------------------------------------------------------------------------------------

interface Node { name: string; data?: Uint8Array[]; size: number; children?: Map<string, Node>; id: number; left: number; right: number; child: number; black: boolean; start: number }
const byteLength = (parts: Uint8Array[]) => parts.reduce((n, p) => n + p.length, 0)

/** Chunks of a compound file with these streams ("Storage/Stream"). Big streams are passed through, not copied. */
export function buildCfb(streams: { path: string; data: Uint8Array | Uint8Array[] }[]): Uint8Array[] {
  const make = (name: string): Node => ({ name, size: 0, id: 0, left: NONE, right: NONE, child: NONE, black: true, start: END })
  const root = make('Root Entry')
  root.children = new Map()
  for (const s of streams) {
    const path = s.path.split('/')
    let at = root
    for (const part of path.slice(0, -1)) {
      let next = at.children!.get(part)
      if (!next) { at.children!.set(part, (next = make(part))); next.children = new Map() }
      at = next
    }
    const leaf = make(path[path.length - 1])
    leaf.data = Array.isArray(s.data) ? s.data : [s.data]
    leaf.size = byteLength(leaf.data)
    at.children!.set(leaf.name, leaf)
  }
  const nodes: Node[] = [root]
  // Siblings form a balanced search tree: shorter names first, then by upper-case code units.
  const link = (n: Node): void => {
    const kids = [...(n.children?.values() ?? [])].sort((a, b) => a.name.length - b.name.length || (a.name.toUpperCase() < b.name.toUpperCase() ? -1 : 1))
    for (const k of kids) { k.id = nodes.length; nodes.push(k) }
    const depth = Math.floor(Math.log2(kids.length || 1))
    const tree = (lo: number, hi: number, d: number): number => {
      if (lo > hi) return NONE
      const mid = (lo + hi) >> 1, k = kids[mid]
      k.left = tree(lo, mid - 1, d + 1)
      k.right = tree(mid + 1, hi, d + 1)
      k.black = d < depth || d === 0
      return k.id
    }
    n.child = tree(0, kids.length - 1, 0)
    for (const k of kids) if (k.children) link(k)
  }
  link(root)

  // Small streams share the mini stream.
  const small = nodes.filter((n) => n.data && n.size > 0 && n.size < CUTOFF), big = nodes.filter((n) => n.data && n.size >= CUTOFF)
  const miniFat: number[] = [], miniParts: Uint8Array[] = []
  for (const n of small) {
    n.start = miniFat.length
    const count = Math.ceil(n.size / MINI)
    for (let i = 1; i <= count; i++) miniFat.push(i === count ? END : n.start + i)
    miniParts.push(...n.data!, new Uint8Array(count * MINI - n.size))
  }
  root.data = miniParts
  root.size = byteLength(miniParts)
  const S = 512, need = (bytes: number) => Math.ceil(bytes / S)
  const dirSectors = need(nodes.length * 128), miniFatSectors = need(miniFat.length * 4), miniSectors = need(root.size)
  const body = dirSectors + miniFatSectors + miniSectors + big.reduce((n, b) => n + need(b.size), 0)
  let fatSectors = 0, difSectors = 0
  for (;;) {
    const f = Math.ceil((body + fatSectors + difSectors) / 128), d = f > 109 ? Math.ceil((f - 109) / 127) : 0
    if (f === fatSectors && d === difSectors) break
    fatSectors = f
    difSectors = d
  }
  const total = body + fatSectors + difSectors
  if (total > 0x3fffff) throw new CfbError('Too much data for this file type (2 GB at most)')
  const fat = new Uint32Array(fatSectors * 128).fill(FREE)
  let next = 0
  const run = (count: number, mark?: number): number => {
    const start = next
    for (let i = 0; i < count; i++) fat[next++] = mark ?? (i === count - 1 ? END : next)
    return count ? start : END
  }
  const fatAt = run(fatSectors, FATSECT), difAt = run(difSectors, DIFSECT), dirAt = run(dirSectors), miniFatAt = run(miniFatSectors)
  root.start = run(miniSectors)
  for (const b of big) b.start = run(need(b.size))

  const header = new Uint8Array(S), h = new DataView(header.buffer)
  header.set(MAGIC)
  h.setUint16(24, 0x3e, true); h.setUint16(26, 3, true); h.setUint16(28, 0xfffe, true); h.setUint16(30, 9, true); h.setUint16(32, 6, true)
  h.setUint32(44, fatSectors, true); h.setUint32(48, dirAt, true); h.setUint32(56, CUTOFF, true)
  h.setUint32(60, miniFatAt, true); h.setUint32(64, miniFatSectors, true); h.setUint32(68, difAt, true); h.setUint32(72, difSectors, true)
  for (let i = 0; i < 109; i++) h.setUint32(76 + i * 4, i < fatSectors ? fatAt + i : FREE, true)
  const dif = new Uint8Array(difSectors * S), dv = new DataView(dif.buffer)
  for (let d = 0; d < difSectors; d++) {
    for (let i = 0; i < 127; i++) { const k = 109 + d * 127 + i; dv.setUint32(d * S + i * 4, k < fatSectors ? fatAt + k : FREE, true) }
    dv.setUint32(d * S + 508, d === difSectors - 1 ? END : difAt + d + 1, true)
  }
  const dir = new Uint8Array(dirSectors * S), e = new DataView(dir.buffer)
  for (let i = 0; i < dirSectors * 4; i++) {
    const at = i * 128, n = nodes[i]
    if (!n) { for (const k of [68, 72, 76]) e.setUint32(at + k, NONE, true); continue }
    for (let c = 0; c < n.name.length; c++) e.setUint16(at + c * 2, n.name.charCodeAt(c), true)
    e.setUint16(at + 64, (n.name.length + 1) * 2, true)
    dir[at + 66] = n === root ? 5 : n.children ? 1 : 2
    dir[at + 67] = n.black ? 1 : 0
    e.setUint32(at + 68, n.left, true); e.setUint32(at + 72, n.right, true); e.setUint32(at + 76, n.child, true)
    e.setUint32(at + 116, n.children && n !== root ? 0 : n.start, true)
    e.setUint32(at + 120, n.size, true)
  }
  const words = (list: ArrayLike<number>, sectors: number) => {
    const out = new Uint8Array(sectors * S).fill(0xff), v = new DataView(out.buffer)
    for (let i = 0; i < list.length; i++) v.setUint32(i * 4, list[i], true)
    return out
  }
  const padded = (n: Node) => [...n.data!, new Uint8Array(need(n.size) * S - n.size)]
  return [header, words(fat, fatSectors), dif, dir, words(miniFat, miniFatSectors), ...padded(root), ...big.flatMap(padded)].filter((p) => p.length)
}
