/** The record layer of .xls files: records with their continuations, and the ways they write text. */
import { Bytes, Damaged, latin } from './bytes'

export interface Rec { id: number; data: Uint8Array; /** Pieces after the first, from CONTINUE records. */ more: Uint8Array[] }

/** Records from `at` on; ends quietly where the stream does. CONTINUE records come with the record they belong to. */
export function* records(b: Uint8Array, at: number): Generator<Rec> {
  let rec: Rec | null = null
  while (at + 4 <= b.length) {
    const id = b[at] | (b[at + 1] << 8), size = b[at + 2] | (b[at + 3] << 8), data = b.subarray(at + 4, at + 4 + size)
    at += 4 + size
    if (id === 0x3c && rec) { rec.more.push(data); continue }
    if (rec) yield rec
    rec = { id, data, more: [] }
  }
  if (rec) yield rec
}
export function whole(r: Rec): Uint8Array {
  if (!r.more.length) return r.data
  const out = new Uint8Array(r.more.reduce((n, p) => n + p.length, r.data.length))
  out.set(r.data)
  let at = r.data.length
  for (const p of r.more) { out.set(p, at); at += p.length }
  return out
}

const PAGES: Record<number, string> = { 10000: 'macintosh', 10007: 'x-mac-cyrillic', 932: 'shift_jis', 936: 'gbk', 949: 'euc-kr', 950: 'big5', 874: 'windows-874', 1200: 'utf-16le', 65001: 'utf-8', 866: 'ibm866' }

/** Text of records: Unicode since Excel 97, the code page of the file before. */
export class XlsText {
  private decoder = new TextDecoder('windows-1252')
  constructor(readonly biff: 5 | 8) {}
  page(cp: number): void {
    const name = PAGES[cp] ?? (cp >= 1250 && cp <= 1258 ? `windows-${cp}` : undefined)
    if (name) try { this.decoder = new TextDecoder(name) } catch { /* unknown here: Western */ }
  }
  ansi = (b: Uint8Array): string => this.decoder.decode(b)
  /** Characters whose count is known, after a byte that tells their width. */
  chars(r: Bytes, n: number): string { return this.biff === 5 ? this.ansi(r.bytes(n)) : r.u8() & 1 ? r.utf16(n) : r.latin(n) }
  /** Count in one byte. */
  short(r: Bytes): string { return this.chars(r, r.u8()) }
  /** Count in two bytes. */
  long(r: Bytes): string { const n = r.u16(); return n || this.biff === 5 ? this.chars(r, n) : (r.left ? r.skip(1) : r, '') }
}

/** Text that may run over CONTINUE records, which repeat the width byte: shared strings, text of notes. */
export class Pieces {
  private i = 0
  private r: Bytes
  constructor(private list: Uint8Array[]) { this.r = new Bytes(list[0] ?? new Uint8Array(0)) }
  private next(): void {
    if (++this.i >= this.list.length) throw new Damaged()
    this.r = new Bytes(this.list[this.i])
  }
  /** At the start of a value: values other than characters do not cross pieces in the middle. */
  private room(): Bytes { while (!this.r.left) this.next(); return this.r }
  u8(): number { return this.room().u8() }
  u16(): number { return this.room().u16() }
  u32(): number { return this.room().u32() }
  skip(n: number): void { while (n > 0) { const r = this.room(), k = Math.min(n, r.left); r.skip(k); n -= k } }
  chars(n: number, wide: boolean): string {
    let out = ''
    for (;;) {
      const k = Math.min(n, wide ? this.r.left >> 1 : this.r.left)
      out += wide ? this.r.utf16(k) : latin(this.r.bytes(k))
      if (!(n -= k)) return out
      this.next()
      wide = !!(this.r.u8() & 1)
    }
  }
  /** Shared string: text and where its fonts change. */
  rich(): { text: string; runs: [at: number, font: number][] } {
    const n = this.u16(), flags = this.u8(), count = flags & 8 ? this.u16() : 0, ext = flags & 4 ? this.u32() : 0
    const text = this.chars(n, !!(flags & 1)), runs: [number, number][] = []
    for (let i = 0; i < count; i++) runs.push([this.u16(), this.u16()])
    this.skip(ext)
    return { text, runs }
  }
}
