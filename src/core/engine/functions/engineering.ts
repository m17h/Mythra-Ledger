/** Engineering functions. */
import type { ErrorValue } from '../../model/types'
import { userRegion } from '../../locale/region'
import { numberText } from '../values'
import { define } from './registry'
import { ERR, isErr, check, collectNumbers, flatten, num, numOr, str, type Scalar, type Value } from './helpers'
import { erf, erfc, factorial } from './special'

const C = 'Engineering'

// ---------------------------------------------------------------------------
// Base conversion (10-digit two's complement like Excel)
// ---------------------------------------------------------------------------

function parseBase(text: Scalar, radix: number): number {
  const s = (typeof text === 'number' ? String(text) : str(text)).trim().toUpperCase()
  if (s.length > 10) throw ERR.NUM
  if (s === '') return 0
  const digits = '0123456789ABCDEF'.slice(0, radix)
  for (const ch of s) if (!digits.includes(ch)) throw ERR.NUM
  let v = parseInt(s, radix)
  const bits = radix === 2 ? 10 : radix === 8 ? 30 : 40
  if (s.length === 10 && v >= Math.pow(2, bits - 1)) v -= Math.pow(2, bits)
  return v
}

function toBase(n: number, radix: number, places: Scalar | undefined): string {
  const bits = radix === 2 ? 10 : radix === 8 ? 30 : 40
  const min = -Math.pow(2, bits - 1)
  const max = Math.pow(2, bits - 1) - 1
  const v = Math.trunc(n)
  if (v < min || v > max) throw ERR.NUM
  if (v < 0) return (Math.pow(2, bits) + v).toString(radix).toUpperCase()
  let s = v.toString(radix).toUpperCase()
  if (places !== undefined) {
    const p = Math.trunc(num(places))
    if (p < 1 || p > 10 || s.length > p) throw ERR.NUM
    s = s.padStart(p, '0')
  }
  return s
}

function conv(from: number, to: number) {
  return ([v, p]: Scalar[]) => toBase(parseBase(v, from), to, p)
}

// ---------------------------------------------------------------------------
// CONVERT
// ---------------------------------------------------------------------------

type Unit = { cat: string; f: number; prefix?: boolean; binary?: boolean }

const U: Record<string, Unit> = {}
function unit(cat: string, names: string[], f: number, prefix = false, binary = false) {
  for (const n of names) U[n] = { cat, f, prefix, binary }
}
// mass (kg base)
unit('mass', ['g'], 1e-3, true)
unit('mass', ['sg'], 14.593902937206363)
unit('mass', ['lbm'], 0.45359237)
unit('mass', ['u'], 1.660538782e-27, true)
unit('mass', ['ozm'], 0.028349523125)
unit('mass', ['grain'], 6.479891e-5)
unit('mass', ['cwt', 'shweight'], 45.359237)
unit('mass', ['uk_cwt', 'lcwt', 'hweight'], 50.80234544)
unit('mass', ['stone'], 6.35029318)
unit('mass', ['ton'], 907.18474)
unit('mass', ['uk_ton', 'LTON', 'brton'], 1016.0469088)
// distance (m)
unit('dist', ['m'], 1, true)
unit('dist', ['mi'], 1609.344)
unit('dist', ['Nmi'], 1852)
unit('dist', ['in'], 0.0254)
unit('dist', ['ft'], 0.3048)
unit('dist', ['yd'], 0.9144)
unit('dist', ['ang'], 1e-10, true)
unit('dist', ['ell'], 1.143)
unit('dist', ['ly'], 9.4607304725808e15, true)
unit('dist', ['parsec', 'pc'], 3.08567758128155e16, true)
unit('dist', ['Picapt', 'Pica'], 0.0254 / 72)
unit('dist', ['pica'], 0.0254 / 6)
unit('dist', ['survey_mi'], 1609.3472186944)
// time (s)
unit('time', ['yr'], 31557600, true)
unit('time', ['day', 'd'], 86400, true)
unit('time', ['hr'], 3600, true)
unit('time', ['mn', 'min'], 60, true)
unit('time', ['sec', 's'], 1, true)
// pressure (Pa)
unit('pressure', ['Pa', 'p'], 1, true)
unit('pressure', ['atm', 'at'], 101325, true)
unit('pressure', ['mmHg'], 133.322, true)
unit('pressure', ['psi'], 6894.75729316836, true)
unit('pressure', ['Torr'], 133.322368421053, true)
// force (N)
unit('force', ['N'], 1, true)
unit('force', ['dyn', 'dy'], 1e-5, true)
unit('force', ['lbf'], 4.4482216152605)
unit('force', ['pond'], 0.00980665, true)
// energy (J)
unit('energy', ['J'], 1, true)
unit('energy', ['e'], 1e-7, true)
unit('energy', ['c'], 4.184, true)
unit('energy', ['cal'], 4.1868, true)
unit('energy', ['eV', 'ev'], 1.602176487e-19, true)
unit('energy', ['HPh', 'hh'], 2684519.53769617)
unit('energy', ['Wh', 'wh'], 3600, true)
unit('energy', ['flb'], 1.3558179483314)
unit('energy', ['BTU', 'btu'], 1055.05585262)
// power (W)
unit('power', ['W', 'w'], 1, true)
unit('power', ['HP', 'h'], 745.69987158227)
unit('power', ['PS'], 735.49875)
// magnetism (T)
unit('magnet', ['T'], 1, true)
unit('magnet', ['ga'], 1e-4, true)
// volume (m3)
unit('volume', ['l', 'L', 'lt'], 1e-3, true)
unit('volume', ['tsp'], 4.92892159375e-6)
unit('volume', ['tspm'], 5e-6)
unit('volume', ['tbs'], 1.478676478125e-5)
unit('volume', ['oz'], 2.95735295625e-5)
unit('volume', ['cup'], 2.365882365e-4)
unit('volume', ['pt', 'us_pt'], 4.73176473e-4)
unit('volume', ['uk_pt'], 5.6826125e-4)
unit('volume', ['qt'], 9.46352946e-4)
unit('volume', ['uk_qt'], 1.1365225e-3)
unit('volume', ['gal'], 3.785411784e-3)
unit('volume', ['uk_gal'], 4.54609e-3)
unit('volume', ['m3', 'm^3'], 1, true)
unit('volume', ['mi3', 'mi^3'], 4168181825.44058)
unit('volume', ['yd3', 'yd^3'], 0.764554857984)
unit('volume', ['ft3', 'ft^3'], 0.028316846592)
unit('volume', ['in3', 'in^3'], 1.6387064e-5)
unit('volume', ['ang3', 'ang^3'], 1e-30, true)
unit('volume', ['barrel'], 0.158987294928)
unit('volume', ['bushel'], 0.03523907016688)
unit('volume', ['regton'], 2.8316846592)
unit('volume', ['MTON'], 1.13267386368)
unit('volume', ['Nmi3', 'Nmi^3'], 1852 ** 3)
unit('volume', ['ly3', 'ly^3'], 9.4607304725808e15 ** 3)
unit('volume', ['Picapt3', 'Picapt^3', 'Pica3', 'Pica^3'], (0.0254 / 72) ** 3)
// area (m2)
unit('area', ['m2', 'm^2'], 1, true)
unit('area', ['mi2', 'mi^2'], 2589988.110336)
unit('area', ['Nmi2', 'Nmi^2'], 3429904)
unit('area', ['in2', 'in^2'], 6.4516e-4)
unit('area', ['ft2', 'ft^2'], 0.09290304)
unit('area', ['yd2', 'yd^2'], 0.83612736)
unit('area', ['ang2', 'ang^2'], 1e-20, true)
unit('area', ['ar'], 100, true)
unit('area', ['ha'], 10000)
unit('area', ['uk_acre'], 4046.8564224)
unit('area', ['us_acre'], 4046.87260987425)
unit('area', ['Morgen'], 2500)
unit('area', ['ly2', 'ly^2'], 9.4607304725808e15 ** 2)
unit('area', ['Picapt2', 'Picapt^2', 'Pica2', 'Pica^2'], (0.0254 / 72) ** 2)
// information (bit)
unit('info', ['bit'], 1, true, true)
unit('info', ['byte'], 8, true, true)
// speed (m/s)
unit('speed', ['m/s', 'm/sec'], 1, true)
unit('speed', ['m/h', 'm/hr'], 1 / 3600, true)
unit('speed', ['mph'], 0.44704)
unit('speed', ['kn'], 1852 / 3600)
unit('speed', ['admkn'], 1853.184 / 3600)

const PREFIX: Record<string, number> = {
  Y: 1e24, Z: 1e21, E: 1e18, P: 1e15, T: 1e12, G: 1e9, M: 1e6, k: 1e3, h: 1e2, da: 10, e: 10, d: 1e-1, c: 1e-2, m: 1e-3, u: 1e-6, n: 1e-9,
  p: 1e-12, f: 1e-15, a: 1e-18, z: 1e-21, y: 1e-24
}
const BIN_PREFIX: Record<string, number> = {
  Yi: 2 ** 80, Zi: 2 ** 70, Ei: 2 ** 60, Pi: 2 ** 50, Ti: 2 ** 40, Gi: 2 ** 30, Mi: 2 ** 20, ki: 2 ** 10
}

function resolveUnit(name: string): { cat: string; f: number } | { cat: 'temp'; t: string; f: number } | null {
  const temps: Record<string, string> = { C: 'C', cel: 'C', F: 'F', fah: 'F', K: 'K', kel: 'K', Rank: 'Rank', Reau: 'Reau' }
  if (temps[name]) return { cat: 'temp', t: temps[name], f: 1 }
  if (U[name]) return U[name]
  for (const [p, f] of Object.entries(BIN_PREFIX)) {
    if (name.startsWith(p)) {
      const u = U[name.slice(p.length)]
      if (u?.binary) return { cat: u.cat, f: u.f * f }
    }
  }
  for (const p of ['da', ...Object.keys(PREFIX).filter((k) => k !== 'da')]) {
    if (name.startsWith(p) && name.length > p.length) {
      const base = name.slice(p.length)
      const u = U[base]
      if (u?.prefix) {
        let f = PREFIX[p]
        if (/\^?[23]$/.test(base) && (u.cat === 'area' || u.cat === 'volume')) f = Math.pow(f, base.endsWith('3') ? 3 : 2)
        return { cat: u.cat, f: u.f * f }
      }
      if (base === 'K' || base === 'kel') return { cat: 'temp', t: 'K', f: PREFIX[p] }
    }
  }
  return null
}

function toKelvin(v: number, t: string): number {
  switch (t) {
    case 'C':
      return v + 273.15
    case 'F':
      return ((v - 32) * 5) / 9 + 273.15
    case 'K':
      return v
    case 'Rank':
      return (v * 5) / 9
    case 'Reau':
      return v * 1.25 + 273.15
  }
  return NaN
}

function fromKelvin(k: number, t: string): number {
  switch (t) {
    case 'C':
      return k - 273.15
    case 'F':
      return ((k - 273.15) * 9) / 5 + 32
    case 'K':
      return k
    case 'Rank':
      return (k * 9) / 5
    case 'Reau':
      return (k - 273.15) / 1.25
  }
  return NaN
}

// ---------------------------------------------------------------------------
// Complex numbers
// ---------------------------------------------------------------------------

interface Cx {
  re: number
  im: number
  /** Empty for a number without an imaginary part. */
  sfx: 'i' | 'j' | ''
}

function parseComplex(v: Scalar): Cx {
  if (isErr(v)) throw v
  if (typeof v === 'number') return { re: v, im: 0, sfx: '' }
  if (typeof v === 'boolean') throw ERR.VALUE
  if (v === null || v === undefined) return { re: 0, im: 0, sfx: '' }
  const s = v.toString().replace(/ /g, '').replaceAll(userRegion().decimal, '.')
  const m = /^([+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?)?(?:([+-])((?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?)?([ij]))?$/.exec(s)
  const pure = /^([+-]?)((?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?)?([ij])$/.exec(s)
  if (pure && !(m && m[1] !== undefined && m[4] === undefined)) {
    const mag = pure[2] === undefined ? 1 : parseFloat(pure[2])
    return { re: 0, im: pure[1] === '-' ? -mag : mag, sfx: pure[3] as 'i' | 'j' }
  }
  if (!m || (m[1] === undefined && m[4] === undefined)) throw ERR.NUM
  const re = m[1] !== undefined ? parseFloat(m[1]) : 0
  let im = 0
  let sfx: Cx['sfx'] = ''
  if (m[4]) {
    const mag = m[3] === undefined ? 1 : parseFloat(m[3])
    im = m[2] === '-' ? -mag : mag
    sfx = m[4] as 'i' | 'j'
  }
  return { re, im, sfx }
}

function formatComplex(c: { re: number; im: number }, suffix = 'i'): string {
  const sfx = suffix || 'i'
  if (!isFinite(c.re) || !isFinite(c.im)) throw ERR.NUM
  const { re, im } = c
  if (im === 0) return numberText(re || 0)
  const text = numberText(im)
  const imStr = text === '1' ? '' : text === '-1' ? '-' : text
  if (re === 0) return `${imStr}${sfx}`
  return `${numberText(re)}${im > 0 ? '+' : ''}${imStr}${sfx}`
}

function cx1(f: (c: Cx) => { re: number; im: number }) {
  return ([v]: Scalar[]) => {
    const c = parseComplex(v)
    return formatComplex(f(c), c.sfx)
  }
}

const cmul = (a: { re: number; im: number }, b: { re: number; im: number }) => ({ re: a.re * b.re - a.im * b.im, im: a.re * b.im + a.im * b.re })
const cdiv = (a: { re: number; im: number }, b: { re: number; im: number }) => {
  const d = b.re * b.re + b.im * b.im
  if (d === 0) throw ERR.NUM
  return { re: (a.re * b.re + a.im * b.im) / d, im: (a.im * b.re - a.re * b.im) / d }
}
const cexp = (c: { re: number; im: number }) => ({ re: Math.exp(c.re) * Math.cos(c.im), im: Math.exp(c.re) * Math.sin(c.im) })
const cln = (c: { re: number; im: number }) => {
  if (c.re === 0 && c.im === 0) throw ERR.NUM
  return { re: Math.log(Math.hypot(c.re, c.im)), im: Math.atan2(c.im, c.re) }
}
const csin = (c: { re: number; im: number }) => ({ re: Math.sin(c.re) * Math.cosh(c.im), im: Math.cos(c.re) * Math.sinh(c.im) })
const ccos = (c: { re: number; im: number }) => ({ re: Math.cos(c.re) * Math.cosh(c.im), im: -Math.sin(c.re) * Math.sinh(c.im) })
const csinh = (c: { re: number; im: number }) => ({ re: Math.sinh(c.re) * Math.cos(c.im), im: Math.cosh(c.re) * Math.sin(c.im) })
const ccosh = (c: { re: number; im: number }) => ({ re: Math.cosh(c.re) * Math.cos(c.im), im: Math.sinh(c.re) * Math.sin(c.im) })
const ONE = { re: 1, im: 0 }
/** 1 / c; beyond the range of numbers it is 0. */
const cinv = (c: { re: number; im: number }) => {
  if (!isFinite(c.re) || !isFinite(c.im)) return { re: 0, im: 0 }
  const r = Math.hypot(c.re, c.im)
  if (r === 0) throw ERR.NUM
  return { re: c.re / r / r, im: -c.im / r / r }
}
// Tangent, secant and cotangent from the double angle
const ctan = ({ re, im }: { re: number; im: number }) => {
  const d = Math.cos(2 * re) + Math.cosh(2 * im)
  return { re: Math.sin(2 * re) / d, im: Math.sinh(2 * im) / d }
}

/** The numbers of IMSUM and IMPRODUCT; i and j do not mix. */
function complexArgs(args: Value[], ctx: Parameters<typeof flatten>[1]): Cx[] {
  const out: Cx[] = []
  for (const a of args) if (a !== undefined) for (const v of flatten(a, ctx)) out.push(parseComplex(v))
  suffixOf(out, ERR.VALUE)
  return out
}

/** The letter of the result of several numbers; i and j do not mix. */
function suffixOf(cs: Cx[], mixed: ErrorValue = ERR.NUM): string {
  const of = new Set(cs.map((c) => c.sfx).filter((x) => x))
  if (of.size > 1) throw mixed
  return [...of][0] ?? 'i'
}

// ---------------------------------------------------------------------------
// Bessel functions
// ---------------------------------------------------------------------------

// The polynomials and recurrences of "Numerical Recipes", good for about eight digits. Excel uses them too,
// so its results agree with ours in all digits, not only in those that are right. Two coefficients of J for x >= 8
// are not those of the book: two digits of one changed places (J0), and one is there twice (J1). The error is about
// 1E-8, and Excel has always had it.

function poly(y: number, ...c: number[]): number {
  let v = 0
  for (let i = c.length - 1; i >= 0; i--) v = c[i] + y * v
  return v
}

function bessj0(x: number): number {
  const ax = Math.abs(x)
  if (ax < 8) {
    const y = x * x
    return (
      poly(y, 57568490574, -13362590354, 651619640.7, -11214424.18, 77392.33017, -184.9052456) /
      poly(y, 57568490411, 1029532985, 9494680.718, 59272.64853, 267.8532712, 1)
    )
  }
  const z = 8 / ax
  const y = z * z
  const xx = ax - 0.785398164
  const a = poly(y, 1, -0.1098628267e-2, 0.2734510407e-4, -0.2073370639e-5, 0.2093887211e-6)
  const b = poly(y, -0.1562499995e-1, 0.1430488765e-3, -0.6911147651e-5, 0.7621095161e-6, -0.934935152e-7)
  return Math.sqrt(0.636619772 / ax) * (Math.cos(xx) * a - z * Math.sin(xx) * b)
}

function bessj1(x: number): number {
  const ax = Math.abs(x)
  if (ax < 8) {
    const y = x * x
    return (
      (x * poly(y, 72362614232, -7895059235, 242396853.1, -2972611.439, 15704.4826, -30.16036606)) /
      poly(y, 144725228442, 2300535178, 18583304.74, 99447.43394, 376.9991397, 1)
    )
  }
  const z = 8 / ax
  const y = z * z
  const xx = ax - 2.356194491
  const a = poly(y, 1, 0.183105e-2, -0.3516396496e-4, -0.3516396496e-4, 0.2457520174e-5, -0.240337019e-6)
  const b = poly(y, 0.04687499995, -0.2002690873e-3, 0.8449199096e-5, -0.88228987e-6, 0.105787412e-6)
  const r = Math.sqrt(0.636619772 / ax) * (Math.cos(xx) * a - z * Math.sin(xx) * b)
  return x < 0 ? -r : r
}

const ACC = 40
const BIG = 1e10

function besselJ(x: number, n: number): number {
  if (n === 0) return bessj0(x)
  if (n === 1) return bessj1(x)
  const ax = Math.abs(x)
  if (ax === 0) return 0
  const tox = 2 / ax
  let r: number
  if (ax > n) {
    let a = bessj0(ax)
    r = bessj1(ax)
    for (let j = 1; j < n; j++) [a, r] = [r, j * tox * r - a]
  } else {
    let sum = 0
    let odd = false
    let next = 0
    let cur = 1
    r = 0
    for (let j = 2 * Math.floor((n + Math.trunc(Math.sqrt(ACC * n))) / 2); j > 0; j--) {
      const prev = j * tox * cur - next
      next = cur
      cur = prev
      if (Math.abs(cur) > BIG) {
        cur /= BIG
        next /= BIG
        r /= BIG
        sum /= BIG
      }
      if (odd) sum += cur
      odd = !odd
      if (j === n) r = next
    }
    r /= 2 * sum - cur
  }
  return x < 0 && n % 2 === 1 ? -r : r
}

function bessi0(x: number): number {
  const ax = Math.abs(x)
  if (ax < 3.75) return poly((x / 3.75) ** 2, 1, 3.5156229, 3.0899424, 1.2067492, 0.2659732, 0.360768e-1, 0.45813e-2)
  return (
    (Math.exp(ax) / Math.sqrt(ax)) *
    poly(3.75 / ax, 0.39894228, 0.1328592e-1, 0.225319e-2, -0.157565e-2, 0.916281e-2, -0.2057706e-1, 0.2635537e-1, -0.1647633e-1, 0.392377e-2)
  )
}

function bessi1(x: number): number {
  const ax = Math.abs(x)
  const r =
    ax < 3.75
      ? ax * poly((x / 3.75) ** 2, 0.5, 0.87890594, 0.51498869, 0.15084934, 0.2658733e-1, 0.301532e-2, 0.32411e-3)
      : (Math.exp(ax) / Math.sqrt(ax)) *
        poly(3.75 / ax, 0.39894228, -0.3988024e-1, -0.362018e-2, 0.163801e-2, -0.1031555e-1, 0.2282967e-1, -0.2895312e-1, 0.1787654e-1, -0.420059e-2)
  return x < 0 ? -r : r
}

function besselI(x: number, n: number): number {
  if (n === 0) return bessi0(x)
  if (n === 1) return bessi1(x)
  if (x === 0) return 0
  const tox = 2 / Math.abs(x)
  let next = 0
  let cur = 1
  let r = 0
  for (let j = 2 * (n + Math.trunc(Math.sqrt(ACC * n))); j > 0; j--) {
    const prev = next + j * tox * cur
    next = cur
    cur = prev
    if (Math.abs(cur) > BIG) {
      cur /= BIG
      next /= BIG
      r /= BIG
    }
    if (j === n) r = next
  }
  r *= bessi0(x) / cur
  return x < 0 && n % 2 === 1 ? -r : r
}

function bessk0(x: number): number {
  if (x <= 2) {
    const y = (x * x) / 4
    return (
      -Math.log(x / 2) * besselI(x, 0) +
      (-0.57721566 + y * (0.4227842 + y * (0.23069756 + y * (0.0348859 + y * (0.00262698 + y * (0.0001075 + y * 0.0000074))))))
    )
  }
  const y = 2 / x
  return (
    (Math.exp(-x) / Math.sqrt(x)) *
    (1.25331414 + y * (-0.07832358 + y * (0.02189568 + y * (-0.01062446 + y * (0.00587872 + y * (-0.0025154 + y * 0.00053208))))))
  )
}

function bessk1(x: number): number {
  if (x <= 2) {
    const y = (x * x) / 4
    return (
      Math.log(x / 2) * besselI(x, 1) +
      (1 / x) * (1 + y * (0.15443144 + y * (-0.67278579 + y * (-0.18156897 + y * (-0.01919402 + y * (-0.00110404 + y * -0.00004686))))))
    )
  }
  const y = 2 / x
  return (
    (Math.exp(-x) / Math.sqrt(x)) *
    (1.25331414 + y * (0.23498619 + y * (-0.0365562 + y * (0.01504268 + y * (-0.00780353 + y * (0.00325614 + y * -0.00068245))))))
  )
}

function bessy0(x: number): number {
  if (x < 8) {
    const y = x * x
    const a = -2957821389.0 + y * (7062834065.0 + y * (-512359803.6 + y * (10879881.29 + y * (-86327.92757 + y * 228.4622733))))
    const b = 40076544269.0 + y * (745249964.8 + y * (7189466.438 + y * (47447.2647 + y * (226.1030244 + y))))
    return a / b + 0.636619772 * besselJ(x, 0) * Math.log(x)
  }
  const z = 8 / x
  const y = z * z
  const xx = x - 0.785398164
  const a = 1 + y * (-0.1098628627e-2 + y * (0.2734510407e-4 + y * (-0.2073370639e-5 + y * 0.2093887211e-6)))
  const b = -0.1562499995e-1 + y * (0.1430488765e-3 + y * (-0.6911147651e-5 + y * (0.7621095161e-6 + y * -0.934945152e-7)))
  return Math.sqrt(0.636619772 / x) * (Math.sin(xx) * a + z * Math.cos(xx) * b)
}

function bessy1(x: number): number {
  if (x < 8) {
    const y = x * x
    const a = x * (-0.4900604943e13 + y * (0.127527439e13 + y * (-0.5153438139e11 + y * (0.7349264551e9 + y * (-0.4237922726e7 + y * 0.8511937935e4)))))
    const b = 0.249958057e14 + y * (0.4244419664e12 + y * (0.3733650367e10 + y * (0.2245904002e8 + y * (0.1020426050e6 + y * (0.3549632885e3 + y)))))
    return a / b + 0.636619772 * (besselJ(x, 1) * Math.log(x) - 1 / x)
  }
  const z = 8 / x
  const y = z * z
  const xx = x - 2.356194491
  const a = 1 + y * (0.183105e-2 + y * (-0.3516396496e-4 + y * (0.2457520174e-5 + y * -0.240337019e-6)))
  const b = 0.04687499995 + y * (-0.2002690873e-3 + y * (0.8449199096e-5 + y * (-0.88228987e-6 + y * 0.105787412e-6)))
  return Math.sqrt(0.636619772 / x) * (Math.sin(xx) * a + z * Math.cos(xx) * b)
}

function recurUp(f0: number, f1: number, x: number, n: number, sign: 1 | -1): number {
  if (n === 0) return f0
  if (n === 1) return f1
  let a = f0
  let b = f1
  for (let k = 1; k < n; k++) {
    const c = ((2 * k) / x) * b * (sign === 1 ? 1 : 1) + (sign === 1 ? -a : a)
    a = b
    b = c
  }
  return b
}

define(C, [
  { name: 'BIN2DEC', sig: 'BIN2DEC(number)', kinds: 'x', desc: 'Converts a binary number to decimal.', fn: ([v]) => parseBase(v, 2) },
  { name: 'BIN2HEX', sig: 'BIN2HEX(number, [places])', kinds: 'xy', desc: 'Converts a binary number to hexadecimal.', fn: conv(2, 16) },
  { name: 'BIN2OCT', sig: 'BIN2OCT(number, [places])', kinds: 'xy', desc: 'Converts a binary number to octal.', fn: conv(2, 8) },
  { name: 'DEC2BIN', sig: 'DEC2BIN(number, [places])', kinds: 'xy', desc: 'Converts a decimal number to binary.', fn: ([v, p]) => toBase(num(v), 2, p) },
  { name: 'DEC2HEX', sig: 'DEC2HEX(number, [places])', kinds: 'xy', desc: 'Converts a decimal number to hexadecimal.', fn: ([v, p]) => toBase(num(v), 16, p) },
  { name: 'DEC2OCT', sig: 'DEC2OCT(number, [places])', kinds: 'xy', desc: 'Converts a decimal number to octal.', fn: ([v, p]) => toBase(num(v), 8, p) },
  { name: 'HEX2BIN', sig: 'HEX2BIN(number, [places])', kinds: 'xy', desc: 'Converts a hexadecimal number to binary.', fn: conv(16, 2) },
  { name: 'HEX2DEC', sig: 'HEX2DEC(number)', kinds: 'x', desc: 'Converts a hexadecimal number to decimal.', fn: ([v]) => parseBase(v, 16) },
  { name: 'HEX2OCT', sig: 'HEX2OCT(number, [places])', kinds: 'xy', desc: 'Converts a hexadecimal number to octal.', fn: conv(16, 8) },
  { name: 'OCT2BIN', sig: 'OCT2BIN(number, [places])', kinds: 'xy', desc: 'Converts an octal number to binary.', fn: conv(8, 2) },
  { name: 'OCT2DEC', sig: 'OCT2DEC(number)', kinds: 'x', desc: 'Converts an octal number to decimal.', fn: ([v]) => parseBase(v, 8) },
  { name: 'OCT2HEX', sig: 'OCT2HEX(number, [places])', kinds: 'xy', desc: 'Converts an octal number to hexadecimal.', fn: conv(8, 16) },
  {
    name: 'BITAND',
    sig: 'BITAND(number1, number2)',
    desc: "Returns a bitwise 'And' of two numbers.",
    fn: ([a, b]) => Number(bits(a) & bits(b))
  },
  { name: 'BITOR', sig: 'BITOR(number1, number2)', desc: "Returns a bitwise 'Or' of two numbers.", fn: ([a, b]) => Number(bits(a) | bits(b)) },
  { name: 'BITXOR', sig: 'BITXOR(number1, number2)', desc: "Returns a bitwise 'Exclusive Or' of two numbers.", fn: ([a, b]) => Number(bits(a) ^ bits(b)) },
  {
    name: 'BITLSHIFT',
    sig: 'BITLSHIFT(number, shift_amount)',
    desc: 'Returns a number shifted left by shift_amount bits.',
    fn: ([a, s]) => {
      const sh = Math.trunc(num(s))
      if (Math.abs(sh) > 53) throw ERR.NUM
      const r = sh >= 0 ? bits(a) << BigInt(sh) : bits(a) >> BigInt(-sh)
      if (r >= 2n ** 48n) throw ERR.NUM
      return Number(r)
    }
  },
  {
    name: 'BITRSHIFT',
    sig: 'BITRSHIFT(number, shift_amount)',
    desc: 'Returns a number shifted right by shift_amount bits.',
    fn: ([a, s]) => {
      const sh = Math.trunc(num(s))
      if (Math.abs(sh) > 53) throw ERR.NUM
      const r = sh >= 0 ? bits(a) >> BigInt(sh) : bits(a) << BigInt(-sh)
      if (r >= 2n ** 48n) throw ERR.NUM
      return Number(r)
    }
  },
  { name: 'DELTA', sig: 'DELTA(number1, [number2])', kinds: 'xy', desc: 'Tests whether two numbers are equal.', fn: ([a, b]) => (num(a) === numOr(b, 0) ? 1 : 0) },
  { name: 'GESTEP', sig: 'GESTEP(number, [step])', kinds: 'xy', desc: 'Tests whether a number is greater than a threshold value.', fn: ([a, b]) => (num(a) >= numOr(b, 0) ? 1 : 0) },
  {
    name: 'ERF',
    sig: 'ERF(lower_limit, [upper_limit])',
    kinds: 'x',
    desc: 'Returns the error function.',
    fn: ([a, b]) => (b === undefined || b === null ? erf(num(a)) : erf(num(b)) - erf(num(a)))
  },
  { name: 'ERF.PRECISE', sig: 'ERF.PRECISE(x)', kinds: 'x', desc: 'Returns the error function.', fn: ([a]) => erf(num(a)) },
  { name: 'ERFC', sig: 'ERFC(x)', kinds: 'x', desc: 'Returns the complementary error function.', fn: ([a]) => erfc(num(a)) },
  { name: 'ERFC.PRECISE', sig: 'ERFC.PRECISE(x)', kinds: 'x', desc: 'Returns the complementary error function.', fn: ([a]) => erfc(num(a)) },
  {
    name: 'CONVERT',
    sig: 'CONVERT(number, from_unit, to_unit)',
    kinds: 'x',
    desc: 'Converts a number from one measurement system to another.',
    fn: ([v, f, t]) => {
      const x = num(v)
      const a = resolveUnit(str(f))
      const b = resolveUnit(str(t))
      if (!a || !b || a.cat !== b.cat) throw ERR.NA
      if ('t' in a && 't' in b) return fromKelvin(toKelvin(x * a.f, a.t), b.t) / b.f
      return check((x * (a as { f: number }).f) / (b as { f: number }).f)
    }
  },
  {
    name: 'COMPLEX',
    sig: 'COMPLEX(real_num, i_num, [suffix])',
    kinds: 'xxy',
    desc: 'Converts real and imaginary coefficients into a complex number.',
    fn: ([r, i, s]) => {
      const sfx = s === undefined || s === null || s === '' ? 'i' : str(s)
      if (sfx !== 'i' && sfx !== 'j') throw ERR.VALUE
      return formatComplex({ re: num(r), im: num(i) }, sfx)
    }
  },
  { name: 'IMREAL', sig: 'IMREAL(inumber)', kinds: 'x', desc: 'Returns the real coefficient of a complex number.', fn: ([v]) => parseComplex(v).re },
  { name: 'IMAGINARY', sig: 'IMAGINARY(inumber)', kinds: 'x', desc: 'Returns the imaginary coefficient of a complex number.', fn: ([v]) => parseComplex(v).im },
  { name: 'IMABS', sig: 'IMABS(inumber)', kinds: 'x', desc: 'Returns the absolute value (modulus) of a complex number.', fn: ([v]) => Math.hypot(parseComplex(v).re, parseComplex(v).im) },
  {
    name: 'IMARGUMENT',
    sig: 'IMARGUMENT(inumber)',
    kinds: 'x',
    desc: 'Returns the argument q, an angle expressed in radians.',
    fn: ([v]) => {
      const c = parseComplex(v)
      if (c.re === 0 && c.im === 0) throw ERR.DIV0
      return Math.atan2(c.im, c.re)
    }
  },
  { name: 'IMCONJUGATE', sig: 'IMCONJUGATE(inumber)', kinds: 'x', desc: 'Returns the complex conjugate of a complex number.', fn: cx1((c) => ({ re: c.re, im: -c.im })) },
  {
    name: 'IMSUM',
    sig: 'IMSUM(inumber1, [inumber2], ...)',
    desc: 'Returns the sum of complex numbers.',
    kinds: 'z',
    fn: (args, ctx) => {
      const cs = complexArgs(args, ctx)
      return formatComplex(cs.reduce((s, c) => ({ re: s.re + c.re, im: s.im + c.im }), { re: 0, im: 0 }), suffixOf(cs))
    }
  },
  {
    name: 'IMSUB',
    sig: 'IMSUB(inumber1, inumber2)',
    kinds: 'x',
    desc: 'Returns the difference of two complex numbers.',
    fn: ([a, b]) => {
      const x = parseComplex(a)
      const y = parseComplex(b)
      return formatComplex({ re: x.re - y.re, im: x.im - y.im }, suffixOf([x, y]))
    }
  },
  {
    name: 'IMPRODUCT',
    sig: 'IMPRODUCT(inumber1, [inumber2], ...)',
    desc: 'Returns the product of 1 to 255 complex numbers.',
    kinds: 'z',
    fn: (args, ctx) => {
      const cs = complexArgs(args, ctx)
      return formatComplex(cs.reduce((s, c) => cmul(s, c), ONE), suffixOf(cs))
    }
  },
  {
    name: 'IMDIV',
    sig: 'IMDIV(inumber1, inumber2)',
    kinds: 'x',
    desc: 'Returns the quotient of two complex numbers.',
    fn: ([a, b]) => {
      const x = parseComplex(a)
      const y = parseComplex(b)
      return formatComplex(cdiv(x, y), suffixOf([x, y]))
    }
  },
  {
    name: 'IMPOWER',
    sig: 'IMPOWER(inumber, number)',
    kinds: 'x',
    desc: 'Returns a complex number raised to an integer power.',
    fn: ([a, n]) => {
      const c = parseComplex(a)
      const p = num(n)
      const r = Math.pow(Math.hypot(c.re, c.im), p)
      const t = Math.atan2(c.im, c.re) * p
      if (c.re === 0 && c.im === 0) {
        if (p <= 0) throw ERR.NUM
        return '0'
      }
      return formatComplex({ re: r * Math.cos(t), im: r * Math.sin(t) }, c.sfx)
    }
  },
  {
    name: 'IMSQRT',
    sig: 'IMSQRT(inumber)',
    kinds: 'x',
    desc: 'Returns the square root of a complex number.',
    fn: cx1((c) => {
      const r = Math.sqrt(Math.hypot(c.re, c.im))
      const t = Math.atan2(c.im, c.re) / 2
      return { re: r * Math.cos(t), im: r * Math.sin(t) }
    })
  },
  { name: 'IMEXP', sig: 'IMEXP(inumber)', kinds: 'x', desc: 'Returns the exponential of a complex number.', fn: cx1(cexp) },
  { name: 'IMLN', sig: 'IMLN(inumber)', kinds: 'x', desc: 'Returns the natural logarithm of a complex number.', fn: cx1(cln) },
  {
    name: 'IMLOG10',
    sig: 'IMLOG10(inumber)',
    kinds: 'x',
    desc: 'Returns the base-10 logarithm of a complex number.',
    fn: cx1((c) => {
      const l = cln(c)
      return { re: l.re / Math.LN10, im: l.im / Math.LN10 }
    })
  },
  {
    name: 'IMLOG2',
    sig: 'IMLOG2(inumber)',
    kinds: 'x',
    desc: 'Returns the base-2 logarithm of a complex number.',
    fn: cx1((c) => {
      const l = cln(c)
      return { re: l.re / Math.LN2, im: l.im / Math.LN2 }
    })
  },
  { name: 'IMSIN', sig: 'IMSIN(inumber)', kinds: 'x', desc: 'Returns the sine of a complex number.', fn: cx1(csin) },
  { name: 'IMCOS', sig: 'IMCOS(inumber)', kinds: 'x', desc: 'Returns the cosine of a complex number.', fn: cx1(ccos) },
  { name: 'IMTAN', sig: 'IMTAN(inumber)', kinds: 'x', desc: 'Returns the tangent of a complex number.', fn: cx1(ctan) },
  { name: 'IMSINH', sig: 'IMSINH(inumber)', kinds: 'x', desc: 'Returns the hyperbolic sine of a complex number.', fn: cx1(csinh) },
  { name: 'IMCOSH', sig: 'IMCOSH(inumber)', kinds: 'x', desc: 'Returns the hyperbolic cosine of a complex number.', fn: cx1(ccosh) },
  { name: 'IMSEC', sig: 'IMSEC(inumber)', kinds: 'x', desc: 'Returns the secant of a complex number.', fn: cx1((c) => cdiv(ONE, ccos(c))) },
  { name: 'IMCSC', sig: 'IMCSC(inumber)', kinds: 'x', desc: 'Returns the cosecant of a complex number.', fn: cx1((c) => cdiv(ONE, csin(c))) },
  { name: 'IMCOT', sig: 'IMCOT(inumber)', kinds: 'x', desc: 'Returns the cotangent of a complex number.', fn: cx1((c) => cinv(ctan(c))) },
  { name: 'IMSECH', sig: 'IMSECH(inumber)', kinds: 'x', desc: 'Returns the hyperbolic secant of a complex number.', fn: cx1((c) => cinv(ccosh(c))) },
  { name: 'IMCSCH', sig: 'IMCSCH(inumber)', kinds: 'x', desc: 'Returns the hyperbolic cosecant of a complex number.', fn: cx1((c) => cinv(csinh(c))) },
  {
    name: 'BESSELJ',
    sig: 'BESSELJ(x, n)',
    kinds: 'x',
    desc: 'Returns the Bessel function Jn(x).',
    fn: ([x, n]) => {
      const k = Math.trunc(num(n))
      if (k < 0) throw ERR.NUM
      return check(besselJ(num(x), k))
    }
  },
  {
    name: 'BESSELI',
    sig: 'BESSELI(x, n)',
    kinds: 'x',
    desc: 'Returns the modified Bessel function In(x).',
    fn: ([x, n]) => {
      const k = Math.trunc(num(n))
      if (k < 0) throw ERR.NUM
      return check(besselI(num(x), k))
    }
  },
  {
    name: 'BESSELK',
    sig: 'BESSELK(x, n)',
    kinds: 'x',
    desc: 'Returns the modified Bessel function Kn(x).',
    fn: ([x, n]) => {
      const v = num(x)
      const k = Math.trunc(num(n))
      if (v <= 0 || k < 0) throw ERR.NUM
      let a = bessk0(v)
      let b = bessk1(v)
      if (k === 0) return a
      for (let j = 1; j < k; j++) {
        const c = a + ((2 * j) / v) * b
        a = b
        b = c
      }
      return check(b)
    }
  },
  {
    name: 'BESSELY',
    sig: 'BESSELY(x, n)',
    kinds: 'x',
    desc: 'Returns the Bessel function Yn(x).',
    fn: ([x, n]) => {
      const v = num(x)
      const k = Math.trunc(num(n))
      if (v <= 0 || k < 0) throw ERR.NUM
      return check(recurUp(bessy0(v), bessy1(v), v, k, 1))
    }
  }
])

function bits(v: Scalar | undefined): bigint {
  const n = num(v)
  if (n < 0 || n !== Math.trunc(n) || n >= 2 ** 48) throw ERR.NUM
  return BigInt(n)
}

void collectNumbers
