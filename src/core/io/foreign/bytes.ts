/** Bounds-checked little-endian reading. Files are untrusted: running past the end throws, it never reads on. */
export class Damaged extends Error { constructor(what = 'The file ends in the middle of a record') { super(what) } }

export class Bytes {
  readonly view: DataView
  at = 0
  constructor(readonly b: Uint8Array) { this.view = new DataView(b.buffer, b.byteOffset, b.byteLength) }
  get left(): number { return this.b.length - this.at }
  private take(n: number): number {
    const at = this.at
    if (n < 0 || at + n > this.b.length) throw new Damaged()
    this.at = at + n
    return at
  }
  skip(n: number): this { this.take(n); return this }
  u8(): number { return this.b[this.take(1)] }
  u16(): number { return this.view.getUint16(this.take(2), true) }
  i16(): number { return this.view.getInt16(this.take(2), true) }
  u32(): number { return this.view.getUint32(this.take(4), true) }
  i32(): number { return this.view.getInt32(this.take(4), true) }
  f64(): number { return this.view.getFloat64(this.take(8), true) }
  bytes(n: number): Uint8Array { const at = this.take(n); return this.b.subarray(at, at + n) }
  utf16(chars: number): string { return utf16(this.bytes(chars * 2)) }
  /** Characters of one byte each (the low half of UTF-16). */
  latin(chars: number): string { return latin(this.bytes(chars)) }
}

const decoder = new TextDecoder('utf-16le', { ignoreBOM: true })
export function utf16(b: Uint8Array): string {
  if (b.length > 48) return decoder.decode(b)
  let s = ''
  for (let i = 0; i + 1 < b.length; i += 2) s += String.fromCharCode(b[i] | (b[i + 1] << 8))
  return s
}
export function latin(b: Uint8Array): string {
  let s = ''
  for (let i = 0; i < b.length; i += 8192) s += String.fromCharCode(...b.subarray(i, i + 8192))
  return s
}

/** RK number: 30 bits of an integer or of a double's top, optionally divided by 100. */
const rkView = new DataView(new ArrayBuffer(8))
export function rkValue(rk: number): number {
  let v: number
  if (rk & 2) v = rk >> 2
  else { rkView.setUint32(4, rk & ~3, true); rkView.setUint32(0, 0, true); v = rkView.getFloat64(0, true) }
  return rk & 1 ? v / 100 : v
}

/** Formula error and cell error codes. */
export const ERRORS: Record<number, string> = { 0: '#NULL!', 7: '#DIV/0!', 15: '#VALUE!', 23: '#REF!', 29: '#NAME?', 36: '#NUM!', 42: '#N/A', 43: '#GETTING_DATA' }
export const errorText = (code: number): string => ERRORS[code] ?? '#VALUE!'
