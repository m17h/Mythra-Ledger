/**
 * Conversion between Cellar's formula text and the OOXML (xlsx) file form.
 *
 * Excel stores functions added after Excel 2007 with a `_xlfn.` prefix (FILTER and SORT also
 * carry `_xlws.`) and LET/LAMBDA parameters as `_xlpm.name`. Without the prefix Excel does not
 * recognise the function when it opens the file and the cell shows #NAME?.
 */
import { formatStructured, formatStructuredFile, mapStructured } from './structured'
import { tokenize } from './tokenizer'
import { normalizeFunctionName, tryParse, type Node as FormulaNode } from './parser'

/** Functions that Excel writes with a `_xlfn.` prefix (Excel 2010+ additions). */
const FUTURE_FUNCTIONS = new Set(
  (
    'ACOT ACOTH AGGREGATE ARABIC BASE BETA.DIST BETA.INV BINOM.DIST BINOM.DIST.RANGE BINOM.INV BITAND BITLSHIFT ' +
    'BITOR BITRSHIFT BITXOR CEILING.MATH CEILING.PRECISE CHISQ.DIST CHISQ.DIST.RT CHISQ.INV CHISQ.INV.RT CHISQ.TEST ' +
    'COMBINA CONCAT CONFIDENCE.NORM CONFIDENCE.T COT COTH COVARIANCE.P COVARIANCE.S CSC CSCH DAYS DECIMAL ' +
    'ECMA.CEILING ERF.PRECISE ERFC.PRECISE EXPON.DIST F.DIST F.DIST.RT F.INV F.INV.RT F.TEST FILTERXML FLOOR.MATH ' +
    'FLOOR.PRECISE FORECAST.ETS FORECAST.ETS.CONFINT FORECAST.ETS.SEASONALITY FORECAST.ETS.STAT FORECAST.LINEAR ' +
    'FORMULATEXT GAMMA GAMMA.DIST GAMMA.INV GAMMALN.PRECISE GAUSS HYPGEOM.DIST IFNA IFS IMCOSH IMCOT IMCSC IMCSCH ' +
    'IMSEC IMSECH IMSINH IMTAN ISFORMULA ISO.CEILING ISOWEEKNUM LOGNORM.DIST LOGNORM.INV MAXIFS MINIFS MODE.MULT ' +
    'MODE.SNGL MUNIT NEGBINOM.DIST NETWORKDAYS.INTL NORM.DIST NORM.INV NORM.S.DIST NORM.S.INV NUMBERVALUE PDURATION ' +
    'PERCENTILE.EXC PERCENTILE.INC PERCENTRANK.EXC PERCENTRANK.INC PERMUTATIONA PHI POISSON.DIST QUARTILE.EXC ' +
    'QUARTILE.INC QUERYSTRING RANK.AVG RANK.EQ RRI SEC SECH SHEET SHEETS SKEW.P STDEV.P STDEV.S SWITCH T.DIST ' +
    'T.DIST.2T T.DIST.RT T.INV T.INV.2T T.TEST TEXTJOIN UNICHAR UNICODE VAR.P VAR.S WEBSERVICE WEIBULL.DIST ' +
    'WORKDAY.INTL XOR Z.TEST ENCODEURL ' +
    // dynamic-array era
    'ANCHORARRAY FILTER RANDARRAY SEQUENCE SINGLE SORT SORTBY UNIQUE XLOOKUP XMATCH LET LAMBDA BYCOL BYROW ' +
    'CHOOSECOLS CHOOSEROWS DROP EXPAND HSTACK ISOMITTED MAKEARRAY MAP REDUCE SCAN TAKE TEXTAFTER TEXTBEFORE ' +
    'TEXTSPLIT TOCOL TOROW VSTACK WRAPCOLS WRAPROWS ARRAYTOTEXT VALUETOTEXT IMAGE GROUPBY PIVOTBY PERCENTOF ' +
    'TRIMRANGE REGEXTEST REGEXEXTRACT REGEXREPLACE STOCKHISTORY FIELDVALUE ' +
    // connected services / AI
    'TRANSLATE DETECTLANGUAGE COPILOT PY'
  ).split(' ')
)
const WORKSHEET_NS = new Set(['FILTER', 'SORT', 'PY'])

/** Trim-range operators are stored in files as _xlfn._TRO_ALL(ref) / _TRO_LEADING(ref) / _TRO_TRAILING(ref). */
const TRO: Record<string, 'all' | 'leading' | 'trailing'> = { _TRO_ALL: 'all', _TRO_LEADING: 'leading', _TRO_TRAILING: 'trailing' }
const TRO_NAME = { all: '_TRO_ALL', leading: '_TRO_LEADING', trailing: '_TRO_TRAILING' } as const
const TRO_COLON = { all: '.:.', leading: '.:', trailing: ':.' } as const

/** Split reference text into its sheet prefix (with "!") and the A1 part. */
function splitRefText(text: string): [string, string] {
  const bang = text.lastIndexOf('!')
  return [text.slice(0, bang + 1), text.slice(bang + 1)]
}

/** Names bound by LET / LAMBDA anywhere in the formula (upper-case, without `_xlpm.`). */
function lambdaParams(node: FormulaNode, out: Set<string>): void {
  const visit = (n: FormulaNode | undefined) => n && lambdaParams(n, out)
  switch (node.type) {
    case 'func': {
      if (node.name === 'LET') {
        node.args.forEach((a, i) => i % 2 === 0 && i < node.args.length - 1 && a.type === 'name' && out.add(a.upper))
      } else if (node.name === 'LAMBDA') {
        node.args.forEach((a, i) => i < node.args.length - 1 && a.type === 'name' && out.add(a.upper))
      }
      node.args.forEach(visit)
      break
    }
    case 'call':
      visit(node.callee)
      node.args.forEach(visit)
      break
    case 'unary':
    case 'postfix':
    case 'spill':
      visit(node.arg)
      break
    case 'bin':
      visit(node.left)
      visit(node.right)
      break
    case 'union':
      node.items.forEach(visit)
      break
  }
}

/** Every node of a formula, outermost first. */
function walk(node: FormulaNode, visit: (n: FormulaNode) => void): void {
  visit(node)
  switch (node.type) {
    case 'func':
      for (const a of node.args) walk(a, visit)
      break
    case 'call':
      walk(node.callee, visit)
      for (const a of node.args) walk(a, visit)
      break
    case 'unary':
    case 'postfix':
    case 'spill':
      walk(node.arg, visit)
      break
    case 'bin':
      walk(node.left, visit)
      walk(node.right, visit)
      break
    case 'union':
      for (const a of node.items) walk(a, visit)
      break
  }
}

function splice(text: string, edits: [at: number, del: number, put: string][]): string {
  let out = '', at = 0
  // (closing brackets at one place come from inside out: a stable sort keeps their order)
  for (const [i, del, put] of edits.sort((a, b) => a[0] - b[0])) {
    out += text.slice(at, i) + put
    at = i + del
  }
  return out + text.slice(at)
}

/** The operators "@" and "#" are functions in files: SINGLE(A1:A4), ANCHORARRAY(A1). (The "@" of [@Column] is another one.) */
const HAS_OPERATOR = /(?<!\[)@|[\w)\]]#/
export function operatorsToFile(formula: string): string {
  const { ast } = tryParse(formula)
  if (!ast) return formula
  const edits: [number, number, string][] = []
  walk(ast, (n) => {
    if (n.type === 'unary' && n.op === '@') edits.push([n.at ?? n.s, 1, 'SINGLE('], [n.arg.e, 0, ')'])
    else if (n.type === 'spill') edits.push([n.at ?? n.s, 0, 'ANCHORARRAY('], [(n.to ?? n.e) - 1, 1, ')'])
  })
  return splice(formula, edits)
}
const OPERAND = new Set(['ref', 'name', 'struct', 'func', 'call', 'spill', 'num', 'str', 'bool', 'err', 'array'])
function operatorsFromFile(formula: string): string {
  const { ast } = tryParse(formula)
  if (!ast) return formula
  const edits: [number, number, string][] = []
  walk(ast, (n) => {
    if (n.type !== 'func' || (n.name !== 'SINGLE' && n.name !== 'ANCHORARRAY') || n.args.length !== 1 || n.args[0].type === 'missing') return
    const from = n.at ?? n.s, a = n.args[0], to = n.to ?? n.e, open = formula.indexOf('(', from) + 1 - from, own = a.at !== undefined || OPERAND.has(a.type)
    if (n.name === 'SINGLE') edits.push([from, open, own ? '@' : '@('], [to - 1, 1, own ? '' : ')'])
    else if (own) edits.push([from, open, ''], [to - 1, 1, '#'])
  })
  return splice(formula, edits)
}

/** Characters the tokenizer accepts inside a function name (tokenizer.ts WORD_CHAR). */
const WORD_CHAR = /[A-Za-z0-9_.\\? -￿]/
/**
 * Cheap, conservative pre-check (IO hot path: 800k formulas per save): false only when
 * `toFileFormula` would return its input unchanged. A function token always ends right before a
 * "(", so every possible function name is a suffix of the word run in front of some "(";
 * trim-range refs need ".:" / ":."; LET/LAMBDA parameters need LET/LAMBDA (both future functions).
 */
export function needsFilePrefix(formula: string): boolean {
  if (formula.includes('.:') || formula.includes(':.')) return true
  if (HAS_OPERATOR.test(formula)) return true
  for (let p = formula.indexOf('('); p >= 0; p = formula.indexOf('(', p + 1)) {
    let j = p
    while (j > 0 && WORD_CHAR.test(formula[j - 1])) j--
    if (p - j > 40) return true
    if (j === p) continue
    const upper = formula.slice(j, p).toUpperCase()
    for (let k = 0; k < upper.length; k++) if (FUTURE_FUNCTIONS.has(k ? upper.slice(k) : upper)) return true
  }
  return false
}

/**
 * References to other workbooks: files say [1]Sheet1!A1 (a number per externalLink part). The model
 * holds them quoted, '[1]Sheet1'!A1 and '[1]'!Name, which every scanner here reads as a sheet name; unquoted, the
 * A1 would be taken for one on the formula's own sheet and move with it.
 */
const EXTERNAL_IN_FILE = /"(?:[^"]|"")*"|'(?:[^']|'')*'|(?<![\w\]\[@.])\[(\d+)\]([\w.:\u0080-\uFFFF]*)!/g
const EXTERNAL_IN_MODEL = /"(?:[^"]|"")*"|'\[(\d+)\]((?:[A-Za-z_][A-Za-z_.]*\d*)?)'!/g
const quoteExternal = (f: string) => f.replace(EXTERNAL_IN_FILE, (m, n: string | undefined, sheet: string) => (n === undefined ? m : `'[${n}]${sheet}'!`))
const unquoteExternal = (f: string) => f.replace(EXTERNAL_IN_MODEL, (m, n: string | undefined, sheet: string) => (n === undefined || /^(?:[A-Z]{1,3}\d+|R\d*C?\d*|C\d*)$/i.test(sheet) ? m : `[${n}]${sheet}!`))

/** A formula that reads another workbook ('[1]Sheet1'!A1 or '[1]'!Name); see links/. */
export const isExternalFormula = (formula: string): boolean => formula.includes('[') && /'\[\d+\](?:[^'\[\]]|'')*'!|(?<![\w\]\[@.])\[\d+\]!/.test(formula)

/** Cellar formula (no leading "=") -> OOXML formula text with `_xlfn.` / `_xlpm.` prefixes. */
export function toFileFormula(formula: string): string {
  if (formula.includes("'[")) formula = unquoteExternal(formula)
  // Files know "this row" only by its long name: Table1[@Qty] is Table1[[#This Row],[Qty]].
  if (formula.includes('[@')) formula = mapStructured(formula, (spec) => (spec.specials.includes('#This Row') ? formatStructuredFile(spec) : null))
  if (!needsFilePrefix(formula)) return formula
  if (HAS_OPERATOR.test(formula)) formula = operatorsToFile(formula)
  const toks = tokenize(formula)
  const params = new Set<string>()
  if (toks.some((t) => t.type === 'function' && /^(?:_xlfn\.)?(LET|LAMBDA)$/i.test(t.text))) {
    const { ast } = tryParse(formula)
    if (ast) lambdaParams(ast, params)
  }
  let out = ''
  for (const t of toks) {
    if (t.type === 'ref' && t.ref?.trim) {
      const [prefix, body] = splitRefText(t.text)
      out += `_xlfn.${TRO_NAME[t.ref.trim]}(${prefix}${body.replace(/\.?:\.?/, ':')})`
      continue
    }
    if (t.type === 'function') {
      const name = normalizeFunctionName(t.text)
      if (FUTURE_FUNCTIONS.has(name) && name === t.text.toUpperCase()) {
        out += (WORKSHEET_NS.has(name) ? '_xlfn._xlws.' : '_xlfn.') + t.text
        continue
      }
    } else if (t.type === 'name' && !t.sheet && params.has(t.text.toUpperCase())) {
      out += '_xlpm.' + t.text
      continue
    }
    out += t.text
  }
  return out
}

const THIS_ROW = /\[#This Row\]/i

/** OOXML formula text -> Cellar formula (drops `_xlfn.`, `_xlws.` and `_xlpm.` prefixes). */
export function fromFileFormula(formula: string): string {
  if (formula.includes('[')) formula = quoteExternal(formula)
  if (THIS_ROW.test(formula)) formula = mapStructured(formula, (spec) => (spec.specials.length === 1 && spec.specials[0] === '#This Row' ? formatStructured(spec) : null))
  // Every rewrite below removes an `_xlfn.` / `_xlws.` / `_xlpm.` prefix (TRO is `_xlfn._TRO_…`).
  if (!/_xl/i.test(formula)) return formula
  let out = ''
  const toks = tokenize(formula)
  for (let i = 0; i < toks.length; i++) {
    const t = toks[i]
    const tro = t.type === 'function' ? TRO[normalizeFunctionName(t.text)] : undefined
    const ref = toks[i + 2]
    if (tro && toks[i + 1]?.type === 'open' && ref?.type === 'ref' && ref.ref && ref.ref.kind !== 'cell' && ref.ref.kind !== 'error' && !ref.ref.trim && toks[i + 3]?.type === 'close') {
      const [prefix, body] = splitRefText(ref.text)
      out += prefix + body.replace(':', TRO_COLON[tro])
      i += 3
      continue
    }
    if (t.type === 'function') out += /^_xlfn\._FV$/i.test(t.text) ? t.text : t.text.replace(/^(?:_xlfn\.|_xlws\.)+/i, '') // (a field of a data type, A1.Price: files have it with and without)
    else if (t.type === 'name') out += t.text.replace(/^_xlpm\./i, '')
    else out += t.text
  }
  return /_xlfn\.(?:SINGLE|ANCHORARRAY)\(/i.test(formula) ? operatorsFromFile(out) : out
}
