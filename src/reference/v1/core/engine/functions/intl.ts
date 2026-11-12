/** BAHTTEXT (Thai baht text) and EUROCONVERT (Euro Currency Tools). */
import { roundHalfAway } from '../values'
import { define } from './registry'
import { ERR, bool, num, str } from './helpers'

// ---------------------------------------------------------------------------
// BAHTTEXT
// ---------------------------------------------------------------------------

const DIGITS = ['ศูนย์', 'หนึ่ง', 'สอง', 'สาม', 'สี่', 'ห้า', 'หก', 'เจ็ด', 'แปด', 'เก้า']
const PLACES = ['', 'สิบ', 'ร้อย', 'พัน', 'หมื่น', 'แสน']

/** Thai words for 0 < n < 1,000,000. `higher`: digits exist above this group (for เอ็ด). */
function group(n: number, higher: boolean): string {
  let s = ''
  const ds = String(n).split('').map(Number)
  const len = ds.length
  for (let i = 0; i < len; i++) {
    const d = ds[i]
    const p = len - 1 - i
    if (d === 0) continue
    if (p === 1) s += d === 1 ? 'สิบ' : d === 2 ? 'ยี่สิบ' : DIGITS[d] + 'สิบ'
    else if (p === 0) s += d === 1 && (n > 9 || higher) ? 'เอ็ด' : DIGITS[d]
    else s += DIGITS[d] + PLACES[p]
  }
  return s
}

export function thaiNumber(n: number, higher = false): string {
  if (n === 0) return DIGITS[0]
  if (n >= 1e6) {
    const hi = Math.floor(n / 1e6)
    const lo = n % 1e6
    return thaiNumber(hi, higher) + 'ล้าน' + (lo ? group(lo, true) : '')
  }
  return group(n, higher)
}

export function bahtText(x: number): string {
  const v = roundHalfAway(x, 2)
  const neg = v < 0
  const a = Math.abs(v)
  let baht = Math.floor(a)
  let satang = Math.round((a - baht) * 100)
  if (satang === 100) {
    baht++
    satang = 0
  }
  let s = ''
  if (baht > 0 || satang === 0) s += thaiNumber(baht) + 'บาท'
  s += satang === 0 ? 'ถ้วน' : thaiNumber(satang) + 'สตางค์'
  return (neg ? 'ลบ' : '') + s
}

// ---------------------------------------------------------------------------
// EUROCONVERT
// ---------------------------------------------------------------------------

/** Fixed EU conversion rates (units per euro) and calculation precision (decimals). */
const EURO: Record<string, { rate: number; digits: number }> = {
  EUR: { rate: 1, digits: 2 },
  BEF: { rate: 40.3399, digits: 0 },
  LUF: { rate: 40.3399, digits: 0 },
  DEM: { rate: 1.95583, digits: 2 },
  ESP: { rate: 166.386, digits: 0 },
  FRF: { rate: 6.55957, digits: 2 },
  IEP: { rate: 0.787564, digits: 2 },
  ITL: { rate: 1936.27, digits: 0 },
  NLG: { rate: 2.20371, digits: 2 },
  ATS: { rate: 13.7603, digits: 2 },
  PTE: { rate: 200.482, digits: 0 },
  FIM: { rate: 5.94573, digits: 2 },
  GRD: { rate: 340.75, digits: 0 },
  SIT: { rate: 239.64, digits: 2 }
}

function roundSignificant(x: number, digits: number): number {
  if (x === 0) return 0
  const e = Math.floor(Math.log10(Math.abs(x)))
  return roundHalfAway(x, digits - 1 - e)
}

export function euroConvert(x: number, source: string, target: string, full = false, triangulation?: number): number {
  const s = EURO[source.toUpperCase()]
  const t = EURO[target.toUpperCase()]
  if (!s || !t) throw ERR.VALUE
  if (triangulation !== undefined && (!Number.isInteger(triangulation) || triangulation < 3)) throw ERR.VALUE
  if (s === t) return x
  let euro = x / s.rate
  if (s !== EURO.EUR && triangulation !== undefined) euro = roundSignificant(euro, triangulation)
  const out = t === EURO.EUR ? euro : euro * t.rate
  return full ? out : roundHalfAway(out, t.digits)
}

define('Text', [
  {
    name: 'BAHTTEXT',
    sig: 'BAHTTEXT(number)',
    desc: 'Converts a number to Thai text and adds a suffix of "Baht".',
    fn: ([n]) => bahtText(num(n))
  }
])

define('Add-in', [
  {
    name: 'EUROCONVERT',
    sig: 'EUROCONVERT(number, source, target, [full_precision], [triangulation_precision])',
    desc: 'Converts a number to euros, from euros to a euro member currency, or between euro member currencies (using the euro as intermediary).',
    fn: ([n, source, target, full, tri]) => euroConvert(num(n), str(source), str(target), full === undefined || full === null ? false : bool(full), tri === undefined || tri === null ? undefined : num(tri))
  }
])
