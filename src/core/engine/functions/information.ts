/** Information functions. */
import { formatAddress } from '../../model/address'
import { isDateFormat } from '../../format'
import type { Node } from '../parser'
import { define } from './registry'
import { implicitIntersect } from '../evaluator'
import { ERR, isErr, LambdaValue, Matrix, RefValue, firstOrEach, num, perCell, sheetPrefix, str, type Scalar, type Value } from './helpers'

const C = 'Information'

const ERROR_TYPES: Record<string, number> = {
  '#NULL!': 1,
  '#DIV/0!': 2,
  '#VALUE!': 3,
  '#REF!': 4,
  '#NAME?': 5,
  '#NUM!': 6,
  '#N/A': 7,
  '#GETTING_DATA': 8,
  '#SPILL!': 9,
  '#CONNECT!': 10,
  '#BLOCKED!': 11,
  '#CALC!': 14
}

function formatCode(fmt: string | undefined): string {
  if (!fmt || fmt === 'General') return 'G'
  if (isDateFormat(fmt)) {
    if (/^m+\/d+\/y+$/i.test(fmt)) return 'D4'
    if (/^d+-mmm-y+$/i.test(fmt)) return 'D1'
    if (/^d+-mmm$/i.test(fmt)) return 'D2'
    if (/^mmm-y+$/i.test(fmt)) return 'D3'
    if (/h+:mm:ss\s*AM\/PM/i.test(fmt)) return 'D6'
    if (/h+:mm\s*AM\/PM/i.test(fmt)) return 'D7'
    if (/h+:mm:ss/i.test(fmt)) return 'D8'
    if (/h+:mm/i.test(fmt)) return 'D9'
    return 'D4'
  }
  const sec = fmt.split(';')
  const first = sec[0]
  const dec = (first.split('.')[1] ?? '').replace(/[^0#?]/g, '').length
  const paren = sec.length > 1 && sec[1].includes('(') ? '()' : ''
  const neg = sec.length > 1 && /\[red\]/i.test(sec[1]) ? '-' : ''
  if (first.includes('%')) return `P${dec}${paren}`
  if (/E[+-]/i.test(first)) return `S${dec}`
  if (first.includes('$')) return `C${dec}${neg}${paren}`
  if (first.includes(',')) return `,${dec}${neg}${paren}`
  return `F${dec}${neg}${paren}`
}

define(C, [
  {
    name: 'ISBLANK',
    sig: 'ISBLANK(value)',
    desc: 'Checks whether a reference is to an empty cell, and returns TRUE or FALSE.',
    kinds: 'e',
    fn: ([v]) => v === null || v === undefined
  },
  { name: 'ISNUMBER', sig: 'ISNUMBER(value)', desc: 'Checks whether a value is a number, and returns TRUE or FALSE.', kinds: 'e', fn: ([v]) => typeof v === 'number' },
  { name: 'ISTEXT', sig: 'ISTEXT(value)', desc: 'Checks whether a value is text, and returns TRUE or FALSE.', kinds: 'e', fn: ([v]) => typeof v === 'string' },
  {
    name: 'ISNONTEXT',
    sig: 'ISNONTEXT(value)',
    desc: 'Checks whether a value is not text (blank cells are not text), and returns TRUE or FALSE.',
    kinds: 'e',
    fn: ([v]) => typeof v !== 'string'
  },
  { name: 'ISLOGICAL', sig: 'ISLOGICAL(value)', desc: 'Checks whether a value is a logical value (TRUE or FALSE), and returns TRUE or FALSE.', kinds: 'e', fn: ([v]) => typeof v === 'boolean' },
  {
    name: 'ISERROR',
    sig: 'ISERROR(value)',
    desc: 'Checks whether a value is an error (#N/A, #VALUE!, #REF!, #DIV/0!, #NUM!, #NAME?, or #NULL!), and returns TRUE or FALSE.',
    kinds: 'e',
    fn: ([v]) => isErr(v)
  },
  {
    name: 'ISERR',
    sig: 'ISERR(value)',
    desc: 'Checks whether a value is an error other than #N/A, and returns TRUE or FALSE.',
    kinds: 'e',
    fn: ([v]) => isErr(v) && v.code !== '#N/A'
  },
  { name: 'ISNA', sig: 'ISNA(value)', desc: 'Checks whether a value is #N/A, and returns TRUE or FALSE.', kinds: 'e', fn: ([v]) => isErr(v) && v.code === '#N/A' },
  {
    name: 'ISFORMULA',
    sig: 'ISFORMULA(reference)',
    desc: 'Checks whether a reference is to a cell containing a formula, and returns TRUE or FALSE.',
    kinds: 'r',
    refOnly: true,
    fn: ([r], ctx) => {
      const a = (r as RefValue).areas[0]
      const has = (row: number, col: number) => ctx.host.getFormula(a.sheetId, row, col) !== undefined
      return perCell(a, has)
    }
  },
  {
    name: 'ISREF',
    sig: 'ISREF(value)',
    desc: 'Checks whether a value is a reference, and returns TRUE or FALSE.',
    kinds: 'l',
    fn: (args: Node[], ctx) => {
      try {
        return ctx.eval(args[0]) instanceof RefValue
      } catch {
        return false
      }
    }
  },
  {
    name: 'ISEVEN',
    sig: 'ISEVEN(number)',
    kinds: 'x',
    desc: 'Returns TRUE if the number is even.',
    fn: ([v]) => {
      if (typeof v === 'boolean') throw ERR.VALUE
      return Math.trunc(num(v)) % 2 === 0
    }
  },
  {
    name: 'ISODD',
    sig: 'ISODD(number)',
    kinds: 'x',
    desc: 'Returns TRUE if the number is odd.',
    fn: ([v]) => {
      if (typeof v === 'boolean') throw ERR.VALUE
      return Math.abs(Math.trunc(num(v)) % 2) === 1
    }
  },
  { name: 'NA', sig: 'NA()', desc: 'Returns the error value #N/A (value not available).', fn: () => ERR.NA },
  {
    name: 'TYPE',
    sig: 'TYPE(value)',
    desc: 'Returns an integer representing the data type of a value: number = 1; text = 2; logical value = 4; error value = 16; array = 64; compound data = 128.',
    kinds: 'a',
    fn: ([v], ctx) => {
      if (v instanceof RefValue) {
        if (!v.isCell) return v.areas.length > 1 ? 16 : 64
        v = ctx.scalar(v)
      }
      if (v instanceof Matrix) return 64
      if (v instanceof LambdaValue) return 128
      if (v === null || typeof v === 'number') return 1
      if (typeof v === 'string') return 2
      if (typeof v === 'boolean') return 4
      return isErr(v) ? 16 : 128 // (a picture)
    }
  },
  {
    name: 'ERROR.TYPE',
    sig: 'ERROR.TYPE(error_val)',
    desc: 'Returns a number matching an error value.',
    kinds: 'e',
    fn: ([v]) => {
      if (!isErr(v)) throw ERR.NA
      return ERROR_TYPES[v.code] ?? ERR.NA
    }
  },
  {
    name: 'N',
    sig: 'N(value)',
    desc: 'Converts non-number values to numbers, dates to serial numbers, TRUE to 1, anything else to 0 (zero).',
    kinds: 'a',
    fn: ([v], ctx) => firstOrEach(v, ctx, (x) => (isErr(x) ? x : typeof x === 'number' ? x : x === true ? 1 : 0))
  },
  {
    name: 'CELL',
    sig: 'CELL(info_type, [reference])',
    desc: 'Returns information about the formatting, location, or contents of the first cell, according to the sheet\'s reading order, in a reference.',
    kinds: 'vr',
    volatile: true,
    refOnly: true,
    fn: ([it, r], ctx) => {
      const info = str(it).toLowerCase()
      const a = r ? (r as RefValue).areas[0] : { sheetId: ctx.sheetId, r1: ctx.row, c1: ctx.col, r2: ctx.row, c2: ctx.col }
      const wb = ctx.host.workbook
      const sheet = wb.getSheet(a.sheetId)
      const cell = sheet?.getCell(a.r1, a.c1)
      const value = ctx.host.readCell(a.sheetId, a.r1, a.c1)
      switch (info) {
        case 'address':
          // of another sheet with its name (and the file's, when it has one)
          return (a.sheetId === ctx.sheetId ? '' : sheetPrefix((wb.props.title ? `[${wb.props.title}]` : '') + (sheet?.name ?? '')) + '!') + formatAddress({ row: a.r1, col: a.c1 }, true, true)
        case 'col':
          return a.c1 + 1
        case 'row':
          return a.r1 + 1
        case 'contents':
          return value
        case 'type':
          return value === null ? 'b' : typeof value === 'string' ? 'l' : 'v'
        case 'filename':
          return wb.props.title ? `[${wb.props.title}]${sheet?.name ?? ''}` : ''
        case 'sheetname':
          return sheet?.name ?? ''
        case 'format':
          return formatCode(wb.styles.get(cell?.styleId ?? sheet?.styleIdAt(a.r1, a.c1)).numberFormat)
        case 'color': {
          const fmt = wb.styles.get(cell?.styleId).numberFormat ?? ''
          return /;\s*\[red\]/i.test(fmt) ? 1 : 0
        }
        case 'parentheses': {
          const fmt = wb.styles.get(cell?.styleId).numberFormat ?? ''
          return /^[^;]*\(/.test(fmt) ? 1 : 0
        }
        case 'prefix': {
          if (typeof value !== 'string') return ''
          const h = wb.styles.get(cell?.styleId).alignment?.horizontal
          return h === 'right' ? '"' : h === 'center' ? '^' : h === 'fill' ? '\\' : "'"
        }
        case 'protect':
          return wb.styles.get(cell?.styleId).protection?.locked === false ? 0 : 1
        case 'width':
          // in characters, and whether it is the standard width
          return Matrix.row([Math.max(0, Math.round(((sheet?.colWidth(a.c1) ?? 64) - 5) / 7)), !sheet?.colWidths.has(a.c1)])
      }
      throw ERR.VALUE
    }
  },
  {
    name: 'INFO',
    sig: 'INFO(type_text)',
    desc: 'Returns information about the current operating environment.',
    volatile: true,
    fn: ([t], ctx) => {
      const wb = ctx.host.workbook
      switch (str(t).toLowerCase()) {
        case 'directory':
          return ''
        case 'numfile':
          return wb.sheets.length
        case 'origin':
          return '$A:$A$1'
        case 'osversion':
          return typeof navigator !== 'undefined' ? navigator.userAgent : 'Mythra Ledger'
        case 'recalc':
          return wb.props.calcMode === 'manual' ? 'Manual' : 'Automatic'
        case 'release':
          return '16.0'
        case 'system':
          return typeof navigator !== 'undefined' && /Mac/i.test(navigator.userAgent) ? 'mac' : 'pcdos'
      }
      throw ERR.VALUE
    }
  },
  {
    name: 'SHEET',
    sig: 'SHEET([value])',
    desc: 'Returns the sheet number of the referenced sheet.',
    kinds: 'a',
    refOnly: true,
    fn: ([v], ctx) => {
      const wb = ctx.host.workbook
      if (v === undefined) return wb.sheetIndex(ctx.sheetId) + 1
      if (v instanceof RefValue) return wb.sheetIndex(v.areas[0].sheetId) + 1
      if (typeof v === 'string') {
        const s = wb.getSheetByName(v)
        if (!s) throw ERR.NA
        return wb.sheetIndex(s.id) + 1
      }
      if (isErr(v)) return v
      throw ERR.NA
    }
  },
  {
    name: 'SINGLE',
    sig: 'SINGLE(value)',
    desc: 'Applies implicit intersection to a value (file-format form of the @ operator).',
    kinds: 'a',
    fn: ([v], ctx) => implicitIntersect(v, ctx)
  },
  {
    name: 'ANCHORARRAY',
    sig: 'ANCHORARRAY(reference)',
    desc: 'Returns the entire spill range anchored at a cell (file-format form of the # operator).',
    kinds: 'r',
    fn: ([r], ctx) => {
      const a = (r as RefValue).areas[0]
      const sp = ctx.host.spillArea(a.sheetId, a.r1, a.c1)
      return isErr(sp) ? sp : new RefValue([sp])
    }
  },
  {
    name: 'SHEETS',
    sig: 'SHEETS([reference])',
    desc: 'Returns the number of sheets in a reference.',
    kinds: 'a',
    refOnly: true,
    fn: ([v], ctx) => {
      if (v === undefined) return ctx.host.workbook.sheets.length
      if (v instanceof RefValue) return new Set(v.areas.map((a) => a.sheetId)).size
      if (isErr(v)) return v
      throw ERR.NA
    }
  }
])

void (null as unknown as Scalar | Value)
