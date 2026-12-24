/** Formulas and cell addresses of OpenDocument files (OpenFormula): `of:=SUM([.A1:.B3];[$'Q 1'.C2])`. */
import { MAX_COLS, MAX_ROWS, colToLetters } from '../../model/address'
import { getFunction } from '../../engine/functions/registry'
import { operatorsToFile, toFileFormula } from '../../engine/fileformat'
import { tokenize, type RefInfo } from '../../engine/tokenizer'
import { isAbsolutePath, sameName, targetsFromPath, type WorkbookLink } from '../../links/model'
import { FUNCTIONS } from './functions'
import { rectText, type Rect } from './package'
import { NoFormula, quoteSheet } from './ptg'

/** A corner of a reference; `row` or `col` missing for whole columns and rows. */
interface Corner { /** Number of the other workbook it is in. */ book?: number; sheet?: string; col?: number; row?: number; absCol: boolean; absRow: boolean; broken?: boolean }
export interface Address { book?: number; sheet?: string; lastSheet?: string; from: Corner; to?: Corner }
/** Moves relative references: those of a formula written for one cell and wanted for another. */
export interface Shift { row: number; col: number }

/** Number of a sheet's workbook among the links. Throws NoFormula when the file has no values of it. */
export type Books = (file: string, sheet: string) => number

/** Cuts at a character outside quotes. */
export function cut(s: string, at: string): string[] {
  const out: string[] = []
  let from = 0, quoted = false
  for (let i = 0; i < s.length; i++) {
    if (s[i] === "'") quoted = !quoted
    else if (s[i] === at && !quoted) { out.push(s.slice(from, i)); from = i + 1 }
  }
  out.push(s.slice(from))
  return out
}
/** Of a reference or of the copy of a sheet: the file and the rest. */
export const OTHER = /^'((?:[^']|'')*)'#(.*)$/s
const CORNER = /^(?:(\$?)([A-Z]{1,3}))?(?:(\$?)([1-9]\d{0,6}))?$/i
function corner(s: string, books?: Books): Corner {
  // Another file: 'file:///C:/x.ods'#$Sheet1.A1
  const link = OTHER.exec(s)
  if (link) {
    const at = corner(link[2])
    if (!books || at.sheet === undefined) throw new NoFormula('link')
    return { ...at, book: books(link[1].replace(/''/g, "'"), at.sheet) }
  }
  const parts = cut(s, '.'), cell = parts.pop()!, name = parts.join('.').replace(/^\$/, '')
  const sheet = !name ? undefined : name.startsWith("'") ? name.slice(1, name.endsWith("'") && name.length > 1 ? -1 : undefined).replace(/''/g, "'") : name
  if (/#REF!/.test(cell) || name === '#REF!') return { sheet: name === '#REF!' ? undefined : sheet, absCol: false, absRow: false, broken: true }
  const m = CORNER.exec(cell)
  if (!m || !cell) throw new NoFormula('reference')
  let col: number | undefined
  if (m[2]) { col = 0; for (const c of m[2].toUpperCase()) col = col * 26 + c.charCodeAt(0) - 64; col-- }
  const row = m[4] ? Number(m[4]) - 1 : undefined
  return { sheet, col, row, absCol: !!m[1], absRow: !!m[3] || (row !== undefined && !m[2] && m[1] === '$'), broken: (col ?? 0) >= MAX_COLS || (row ?? 0) >= MAX_ROWS }
}
/** `Sheet1.$A$1:.B3`, as in brackets and in attributes. */
export function address(s: string, books?: Books): Address {
  const parts = cut(s, ':')
  if (parts.length > 2) throw new NoFormula('reference')
  const from = corner(parts[0], books), to = parts.length > 1 ? corner(parts[1], books) : undefined
  if (from.book !== undefined && to && (to.book ?? from.book) !== from.book || from.book === undefined && to?.book !== undefined) throw new NoFormula('link')
  return { book: from.book, sheet: from.sheet, lastSheet: to?.sheet !== undefined && to.sheet !== from.sheet ? to.sheet : undefined, from, to }
}
export function rectOf(a: Address): Rect | undefined {
  const { from, to = from } = a
  if (from.broken || to.broken) return undefined
  const r1 = from.row ?? 0, r2 = to.row ?? MAX_ROWS - 1, c1 = from.col ?? 0, c2 = to.col ?? MAX_COLS - 1
  return { r1: Math.min(r1, r2), r2: Math.max(r1, r2), c1: Math.min(c1, c2), c2: Math.max(c1, c2) }
}
/** Ranges of an attribute that lists them with spaces between, by sheet. */
export function rangesOf(list: string): { sheet?: string; rect: Rect }[] {
  const out: { sheet?: string; rect: Rect }[] = []
  for (const s of cut(list.trim(), ' ')) {
    if (!s) continue
    try { const a = address(s), rect = rectOf(a); if (rect) out.push({ sheet: a.sheet, rect }) } catch (e) { if (!(e instanceof NoFormula)) throw e }
  }
  return out
}
const wrap = (n: number, by: number, size: number): number => (((n + by) % size) + size) % size
export function addressText(a: Address, shift?: Shift, sheet: (name: string) => string = (s) => s): string {
  const { from, to } = a
  const names = a.sheet === undefined ? '' : a.book !== undefined ? `'[${a.book}]${(a.lastSheet === undefined ? a.sheet : `${a.sheet}:${a.lastSheet}`).replace(/'/g, "''")}'!` : a.lastSheet === undefined ? quoteSheet(sheet(a.sheet)) + '!' : (() => { const x = sheet(a.sheet), y = sheet(a.lastSheet); return (quoteSheet(x) === x && quoteSheet(y) === y ? `${x}:${y}` : `'${`${x}:${y}`.replace(/'/g, "''")}'`) + '!' })()
  if (from.broken || to?.broken) return names + '#REF!'
  const col = (c: Corner) => (c.absCol ? '$' : '') + colToLetters(c.absCol || !shift ? c.col! : wrap(c.col!, shift.col, MAX_COLS))
  const row = (c: Corner) => (c.absRow ? '$' : '') + ((c.absRow || !shift ? c.row! : wrap(c.row!, shift.row, MAX_ROWS)) + 1)
  if (!to) { if (from.col === undefined || from.row === undefined) throw new NoFormula('reference'); return names + col(from) + row(from) }
  if (a.lastSheet !== undefined && from.row !== undefined && from.col !== undefined && from.row === to.row && from.col === to.col) return names + col(from) + row(from)
  const whole = from.row === undefined || to.row === undefined || (from.row === 0 && to.row === MAX_ROWS - 1)
  if (whole && from.col !== undefined && to.col !== undefined) return `${names}${col(from)}:${col(to)}`
  // 1024 columns were all there were in LibreOffice for long.
  if (from.row !== undefined && to.row !== undefined && (from.col === undefined || to.col === undefined || (from.col === 0 && (to.col === MAX_COLS - 1 || to.col === 1023)))) return `${names}${row(from)}:${row(to)}`
  if (from.row === undefined || to.row === undefined || from.col === undefined || to.col === undefined) throw new NoFormula('reference')
  return `${names}${col(from)}${row(from)}:${col(to)}${row(to)}`
}

/** Functions whose names differ. A few have another name only with a certain number of arguments. */
const RENAMED: Record<string, string> = {
  JIS: 'DBCS', B: 'BINOM.DIST.RANGE', CHISQDIST: 'CHISQ.DIST', CHISQINV: 'CHISQ.INV', FDIST: 'F.DIST', FINV: 'F.INV', FORMULA: 'FORMULATEXT', SKEWP: 'SKEW.P',
  NORMSDIST: 'NORM.S.DIST', 'ORG.LIBREOFFICE.FORECAST.ETS.ADD': 'FORECAST.ETS', 'COM.SUN.STAR.SHEET.ADDIN.ANALYSIS.GETWEEKNUM': 'WEEKNUM'
}
/** The same for OpenFormula's own names of the functions Excel has under another one. */
const TO_OPEN: Record<string, string> = {
  DBCS: 'JIS', 'SKEW.P': 'SKEWP', FORMULATEXT: 'FORMULA', CHIDIST: 'LEGACY.CHIDIST', CHIINV: 'LEGACY.CHIINV', CHITEST: 'LEGACY.CHITEST', FDIST: 'LEGACY.FDIST', FINV: 'LEGACY.FINV', NORMSDIST: 'LEGACY.NORMSDIST', NORMSINV: 'LEGACY.NORMSINV', TDIST: 'LEGACY.TDIST',
  // The same names Excel writes: it does not know its newer ones in these files.
  'CHISQ.DIST': 'CHISQDIST', 'CHISQ.INV': 'CHISQINV', 'F.DIST': 'FDIST', 'F.INV': 'FINV', 'CHISQ.DIST.RT': 'LEGACY.CHIDIST', 'CHISQ.INV.RT': 'LEGACY.CHIINV', 'CHISQ.TEST': 'LEGACY.CHITEST', 'F.DIST.RT': 'LEGACY.FDIST', 'F.INV.RT': 'LEGACY.FINV', 'NORM.S.INV': 'LEGACY.NORMSINV',
  'CEILING.MATH': 'CEILING', 'FLOOR.MATH': 'FLOOR', 'MODE.SNGL': 'MODE', 'STDEV.S': 'STDEV', 'STDEV.P': 'STDEVP', 'VAR.S': 'VAR', 'VAR.P': 'VARP', 'RANK.EQ': 'RANK', 'PERCENTILE.INC': 'PERCENTILE', 'QUARTILE.INC': 'QUARTILE', 'PERCENTRANK.INC': 'PERCENTRANK', 'COVARIANCE.P': 'COVAR', 'GAMMALN.PRECISE': 'GAMMALN',
  'NORM.DIST': 'NORMDIST', 'NORM.INV': 'NORMINV', 'LOGNORM.DIST': 'LOGNORMDIST', 'LOGNORM.INV': 'LOGINV', 'BINOM.DIST': 'BINOMDIST', 'BINOM.INV': 'CRITBINOM', 'POISSON.DIST': 'POISSON', 'EXPON.DIST': 'EXPONDIST', 'GAMMA.DIST': 'GAMMADIST', 'GAMMA.INV': 'GAMMAINV', 'BETA.INV': 'BETAINV', 'T.INV.2T': 'TINV',
  'WEIBULL.DIST': 'WEIBULL', 'HYPGEOM.DIST': 'HYPGEOMDIST', 'CONFIDENCE.NORM': 'CONFIDENCE', 'Z.TEST': 'ZTEST', 'ERFC.PRECISE': 'ERFC'
}
/** Functions OpenFormula knows by the name Excel uses, and those Excel leaves without Microsoft's prefix. */
const SAME = new Set(('ABS ACCRINT ACCRINTM ACOS ACOSH ACOT ACOTH ADDRESS AMORDEGRC AMORLINC AND ARABIC AREAS ASC ASIN ASINH ATAN ATAN2 ATANH AVEDEV AVERAGE AVERAGEA AVERAGEIF AVERAGEIFS BASE BESSELI BESSELJ BESSELK BESSELY BETAINV BIN2DEC BIN2HEX BIN2OCT BINOMDIST BITAND BITLSHIFT BITOR BITRSHIFT BITXOR CELL CHAR CHOOSE CLEAN CODE COLUMN COLUMNS COMBIN COMBINA COMPLEX CONCATENATE CONFIDENCE CONVERT CORREL COS COSH COT COTH COUNT COUNTA COUNTBLANK COUNTIF COUNTIFS COUPDAYBS COUPDAYS COUPDAYSNC COUPNCD COUPNUM COUPPCD COVAR CRITBINOM CSC CSCH CUMIPMT CUMPRINC DATE DATEDIF DATEVALUE DAVERAGE DAY DAYS DAYS360 DB DCOUNT DCOUNTA DDB DEC2BIN DEC2HEX DEC2OCT DECIMAL DEGREES DELTA DEVSQ DGET DISC DMAX DMIN DOLLAR DOLLARDE DOLLARFR DPRODUCT DSTDEV DSTDEVP DSUM DURATION DVAR DVARP EDATE EFFECT EOMONTH ERF ERFC ERROR.TYPE EVEN EXACT EXP EXPONDIST FACT FACTDOUBLE FALSE FIND FINDB FISHER FISHERINV FIXED FORECAST FREQUENCY FTEST FV FVSCHEDULE GAMMA GAMMADIST GAMMAINV GAMMALN GAUSS GCD GEOMEAN GESTEP GETPIVOTDATA GROWTH HARMEAN HEX2BIN HEX2DEC HEX2OCT HLOOKUP HOUR HYPERLINK IF IFERROR IFNA IMABS IMAGINARY IMARGUMENT IMCONJUGATE IMCOS IMCOSH IMCOT IMCSC IMCSCH IMDIV IMEXP IMLN IMLOG10 IMLOG2 IMPOWER IMPRODUCT IMREAL IMSEC IMSECH IMSIN IMSINH IMSQRT IMSUB IMSUM IMTAN INDEX INDIRECT INFO INT INTERCEPT INTRATE IPMT IRR ISBLANK ISERR ISERROR ISEVEN ISFORMULA ISLOGICAL ISNA ISNONTEXT ISNUMBER ISODD ISOWEEKNUM ISPMT ISREF ISTEXT KURT LARGE LCM LEFT LEFTB LEN LENB LINEST LN LOG LOG10 LOGEST LOGINV LOOKUP LOWER MATCH MAX MAXA MDETERM MDURATION MEDIAN MID MIDB MIN MINA MINUTE MINVERSE MIRR MMULT MOD MODE MONTH MROUND MULTINOMIAL MUNIT N NA NEGBINOMDIST NETWORKDAYS NOMINAL NORMDIST NORMINV NOT NOW NPER NPV NUMBERVALUE OCT2BIN OCT2DEC OCT2HEX ODD ODDFPRICE ODDFYIELD ODDLPRICE ODDLYIELD OFFSET OR PDURATION PEARSON PERCENTILE PERCENTRANK PERMUT PERMUTATIONA PHI PI PMT POISSON POWER PPMT PRICE PRICEDISC PRICEMAT PROB PRODUCT PROPER PV QUARTILE QUOTIENT RADIANS RAND RANDBETWEEN RANK RATE RECEIVED REPLACE REPLACEB REPT RIGHT RIGHTB ROMAN ROUND ROUNDDOWN ROUNDUP ROW ROWS RRI RSQ SEARCH SEARCHB SEC SECH SECOND SERIESSUM SHEET SHEETS SIGN SIN SINH SKEW SLN SLOPE SMALL SQRT SQRTPI STANDARDIZE STDEV STDEVA STDEVP STDEVPA STEYX SUBSTITUTE SUBTOTAL SUM SUMIF SUMIFS SUMPRODUCT SUMSQ SUMX2MY2 SUMX2PY2 SUMXMY2 SYD T TAN TANH TBILLEQ TBILLPRICE TBILLYIELD TEXT TIME TIMEVALUE TINV TODAY TRANSPOSE TREND TRIM TRIMMEAN TRUE TRUNC TTEST TYPE UNICHAR UNICODE UPPER VALUE VAR VARA VARP VARPA VDB VLOOKUP WEEKDAY WEEKNUM WEIBULL WORKDAY XIRR XNPV XOR YEAR YEARFRAC YIELD YIELDDISC YIELDMAT ZTEST BINOM.DIST.RANGE FORECAST.LINEAR FORECAST.ETS FORECAST.ETS.CONFINT FORECAST.ETS.SEASONALITY FORECAST.ETS.STAT TRIMRANGE EUROCONVERT').split(' '))

const EXCEL = new Set([...FUNCTIONS.values()].map(([name]) => name))
function functionName(name: string, args: number): string {
  const upper = name.toUpperCase()
  if (upper === 'COM.MICROSOFT.SINGLE' || upper === 'COM.MICROSOFT.ANCHORARRAY') return '_xlfn.' + upper.slice(14)
  let plain = upper.replace(/^(COM\.MICROSOFT|LEGACY|ORG\.LIBREOFFICE|ORG\.OPENOFFICE|_XLFN|COM\.SUN\.STAR\.SHEET\.ADDIN\.ANALYSIS\.GET(?=.))\.?/, '')
  if (plain === upper || upper.startsWith('ORG.')) plain = RENAMED[upper] ?? plain
  if (plain === upper) {
    if (args === 3 && (upper === 'CEILING' || upper === 'FLOOR')) plain = upper + '.MATH'
    else if (args === 5 && upper === 'HYPGEOMDIST') plain = 'HYPGEOM.DIST'
    else if (args === 4 && upper === 'LOGNORMDIST') plain = 'LOGNORM.DIST'
    else if (args === 6 && upper === 'BETADIST') plain = ''
  }
  if (!plain || (!getFunction(plain) && !EXCEL.has(plain))) throw new NoFormula('function')
  return plain
}

const TOKEN = /\s+|"(?:[^"]|"")*"|\[|[-+*/^&=<>%(){}:]|[;~!|]|\$\$(?:'(?:[^']|'')*'|[\p{L}_\\][\p{L}\p{N}_.\\?]*)|#(?:N\/A|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|NULL!|SPILL!|CALC!)|(?:\d+\.?\d*|\.\d+)(?:E[+-]?\d+)?|[\p{L}_\\][\p{L}\p{N}_.\\?]*/iuy

/**
 * Formula text of an .xlsx file. Throws NoFormula for what Excel has no counterpart of.
 * `sheet` gives a sheet's name here: some characters are not allowed in Excel's. Without `books`,
 * references to other files are refused.
 */
export function fromOpen(source: string, sheet?: (name: string) => string, shift?: Shift, books?: Books): string {
  const m = /^\s*(?:([a-z][\w-]*):)?=?/i.exec(source)!, space = m[1]?.toLowerCase()
  const s = source.slice(m[0].length)
  if (space === 'msoxl') return toFileFormula(s)
  if (space !== undefined && space !== 'of' && space !== 'oooc') throw new NoFormula('language')
  if (s.length > 100_000) throw new NoFormula('length')
  const out: string[] = []
  /** Open brackets: where the name and the present argument are in `out`, and whether that one unites ranges. */
  const levels: { name: number; from: number; union: boolean; args: number; empty: boolean }[] = []
  let at = 0, array = false
  const top = () => levels[levels.length - 1]
  /** Ranges united in an argument need brackets of their own in Excel. */
  const argument = (l: (typeof levels)[number]) => { if (l.union && l.name >= 0) { out[l.from] = '(' + (out[l.from] ?? ''); out.push(')') } l.union = false; l.from = out.length }
  while (at < s.length) {
    TOKEN.lastIndex = at
    const t = TOKEN.exec(s)?.[0]
    if (t === undefined) throw new NoFormula('text')
    at += t.length
    const level = top()
    if (level && t.trim() && t !== ')') level.empty = false
    if (t === '[') {
      let end = at, quoted = false
      while (end < s.length && (quoted || s[end] !== ']')) { if (s[end] === "'") quoted = !quoted; end++ }
      if (end >= s.length) throw new NoFormula('reference')
      const ref = s.slice(at, end)
      out.push(ref === '#REF!' ? '#REF!' : addressText(address(ref, books), shift, sheet))
      at = end + 1
    } else if (t === '{') { array = true; out.push(t) } else if (t === '}') { array = false; out.push(t) }
    else if (t === ';') { if (level && !array) { argument(level); level.args++; out.push(','); level.from = out.length } else out.push(',') }
    else if (t === '|') { if (!array) throw new NoFormula('text'); out.push(';') }
    else if (t === '~') { if (level) level.union = true; out.push(',') }
    else if (t === '!') out.push(' ')
    else if (t === '(') {
      if (levels.length > 200) throw new NoFormula('depth')
      const call = out.length > 0 && /^[\p{L}_\\][\p{L}\p{N}_.\\?]*$/u.test(out[out.length - 1])
      out.push(t)
      levels.push({ name: call ? out.length - 2 : -1, from: out.length, union: false, args: 1, empty: true })
    } else if (t === ')') {
      if (!level) throw new NoFormula('text')
      argument(level)
      levels.pop()
      if (level.name >= 0) out[level.name] = functionName(out[level.name], level.empty ? 0 : level.args)
      out.push(t)
    } else if (t.startsWith('$$')) { if (t[2] === "'") throw new NoFormula('name'); out.push(t.slice(2)) }
    else out.push(t)
  }
  if (levels.length || !out.join('').trim()) throw new NoFormula('text')
  // Here all formulas give one value: the first of a list, unless they say otherwise.
  const text = out.join(''), single = /^_xlfn\.SINGLE\((.*)\)$/is.exec(text)
  return toFileFormula(single && balanced(single[1]) ? single[1] : text)
}
function balanced(s: string): boolean {
  let n = 0
  for (const c of s.replace(/"[^"]*"/g, '')) { if (c === '(') n++; else if (c === ')' && --n < 0) return false }
  return n === 0
}

const quoteOpen = (name: string): string => (/^[\p{L}_][\p{L}\p{N}_]*$/u.test(name) ? name : `'${name.replace(/'/g, "''")}'`)
/** The address of a linked workbook as OpenDocument files have it: `file:///C:/x%20y.ods`. */
export function linkIri(link: WorkbookLink): string {
  // (Excel does not take '' for one quote here)
  const iri = targetsFromPath(link.path).target.replace(/\\/g, '/').replace(/'/g, '%27')
  return isAbsolutePath(link.path) ? iri.replace(/^file:\/{5}/, 'file://') : iri
}
const LINKED = /^\[(\d+)\](.*)$/s
/** `Sheet1.$A$1:.B2`, without the brackets formulas want around it; undefined for data of other programs. */
export function refToOpen(r: RefInfo, links?: readonly WorkbookLink[]): string | undefined {
  const other = LINKED.exec(r.sheet ?? ''), link = other ? links?.[Number(other[1]) - 1] : undefined
  if (other) return link && !link.other && other[2] ? `'${linkIri(link)}'#${refToOpen({ ...r, sheet: other[2] })}` : undefined
  const from = r.sheet === undefined ? '' : `$${quoteOpen(r.sheet)}`, to = r.sheet2 === undefined ? '' : `$${quoteOpen(r.sheet2)}`
  if (r.kind === 'error') return `${from}.#REF!`
  const whole = r.kind === 'cols' ? { ar1: true, ar2: true } : r.kind === 'rows' ? { ac1: true, ac2: true } : {}, x = { ...r, ...whole }
  const a = `${from}.${x.ac1 ? '$' : ''}${colToLetters(x.c1)}${x.ar1 ? '$' : ''}${x.r1 + 1}`
  return r.kind === 'cell' && !r.sheet2 ? a : `${a}:${to}.${x.ac2 ? '$' : ''}${colToLetters(x.c2)}${x.ar2 ? '$' : ''}${x.r2 + 1}`
}
export function rangeToOpen(sheet: string, r: Rect, fixed = false): string {
  const at = (row: number, col: number) => `${fixed ? '$' : ''}${quoteOpen(sheet)}.${fixed ? '$' : ''}${colToLetters(col)}${fixed ? '$' : ''}${row + 1}`
  return `${at(r.r1, r.c1)}:${at(r.r2, r.c2)}`
}
/** What a name of another workbook stands for there. The format has no names of others, so formulas get the range itself. */
function linkedName(text: string, prefix: string, links?: readonly WorkbookLink[]): string | undefined {
  const m = LINKED.exec(prefix), link = m && links?.[Number(m[1]) - 1], name = text.slice(text.lastIndexOf('!') + 1)
  if (!link || link.other) return undefined
  const mine = link.names.filter((n) => sameName(n.name, name)), hit = mine.find((n) => (m[2] ? n.sheet !== undefined && sameName(n.sheet, m[2]) : n.sheet === undefined)) ?? mine.find((n) => n.sheet === undefined)
  const toks = tokenize(hit?.refersTo ?? '').filter((t) => t.type !== 'whitespace'), ref = toks[0]?.ref
  return toks.length === 1 && ref?.sheet !== undefined && ref.kind !== 'error' ? refToOpen({ ...ref, sheet: `[${m[1]}]${ref.sheet}` }, links) : undefined
}
/**
 * A formula of the model as OpenFormula, with table references already turned into ranges; undefined when that has no
 * words for it. `links`: the workbooks that references to others mean.
 */
export function toOpen(formula: string, links?: readonly WorkbookLink[]): string | undefined {
  const out: string[] = [], stack: boolean[] = []
  let array = 0
  // ("@" as Excel writes it here; "#" has no words)
  const toks = tokenize(formula.includes('@') ? operatorsToFile(formula) : formula)
  for (let i = 0; i < toks.length; i++) {
    const t = toks[i]
    switch (t.type) {
      case 'ref': { const ref = t.ref && !t.ref.trim ? refToOpen(t.ref, links) : undefined; if (ref === undefined) return undefined; out.push(`[${ref}]`); break }
      case 'function': { const name = t.text.toUpperCase().replace(/^_XLFN\.(_XLWS\.)?/, ''); if (name === 'BETA.DIST' || name === 'ANCHORARRAY') return undefined; out.push(SAME.has(name) ? name : TO_OPEN[name] ?? `COM.MICROSOFT.${name}`); break }
      case 'open': stack.push(toks[i - 1]?.type === 'function'); out.push('('); break
      case 'close': stack.pop(); out.push(')'); break
      case 'comma': out.push(array ? ';' : stack[stack.length - 1] ? ';' : '~'); break
      case 'semicolon': if (!array) return undefined; out.push('|'); break
      case 'arrayOpen': array++; out.push('{'); break
      case 'arrayClose': array--; out.push('}'); break
      case 'structured': case 'unknown': return undefined
      case 'name': {
        if (!t.sheet) { out.push(`$$${t.text}`); break }
        const ref = linkedName(t.text, t.sheet, links)
        if (ref === undefined) return undefined
        out.push(`[${ref}]`)
        break
      }
      case 'operator': if (t.text === '@' || t.text === '#' || t.text === ':') return undefined; out.push(t.text); break
      case 'whitespace': {
        // Between two ranges a space is an operator.
        const a = toks[i - 1]?.type, b = toks[i + 1]?.type, range = (x?: string) => x === 'ref' || x === 'name' || x === 'function'
        out.push((range(a) || a === 'close') && (range(b) || b === 'open') ? '!' : t.text)
        break
      }
      case 'bool': out.push(array ? t.text : `${t.text}()`); break
      default: out.push(t.text)
    }
  }
  return 'of:=' + out.join('')
}
