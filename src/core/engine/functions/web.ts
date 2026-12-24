/**
 * FILTERXML; WEBSERVICE and IMAGE, which read the web through core/online once the user has allowed
 * it; and the functions that need a service nobody offers without an account or key (STOCKHISTORY,
 * TRANSLATE, DETECTLANGUAGE, COPILOT, PY, RTD, CUBE*). Those are recognised names that return the error Excel shows when the service is unavailable — files that use them
 * open without #NAME?. A value cached in the file (computed by Excel) is kept while the formula
 * is unchanged, the way Excel shows the last result until it can reach the service.
 */
import { isError, pictureValue, type ErrorValue } from '../../model/types'
import { MAX_ANSWER, onlineKey, webAddress, type OnlineAnswer } from '../../online'
import type { Ctx } from '../evaluator'
import { US } from '../../locale/region'
import { errorFromCode, parseNumber } from '../values'
import { tryParse } from '../parser'
import { define, type FnSpec } from './registry'
import { ERR, isErr, Matrix, num, str, type Scalar } from './helpers'
import { evaluateXPath, parseXml, XmlError } from './xpath'

/**
 * The value Excel saved for the cell, when the WHOLE formula is a single call to `name` (e.g.
 * =CUBEVALUE("conn",...)); otherwise `e`. Only at that whole-cell boundary is the saved value the
 * function's result: inside a larger expression (=CUBEVALUE(...)+1) the cell holds a different
 * value, and reusing it would feed the result back into itself on every recalculation.
 * The saved value survives until the formula is edited (a new formula starts with no value).
 */
function unavailable(name: string, e: ErrorValue, ctx: Ctx): Scalar {
  const f = ctx.host.getFormula(ctx.sheetId, ctx.row, ctx.col)
  const ast = f ? tryParse(f).ast : undefined
  if (ast && ast.type === 'func' && ast.name === name) {
    const v = ctx.host.workbook.getSheet(ctx.sheetId)?.getCell(ctx.row, ctx.col)?.value
    if (v !== null && v !== undefined && !(isErr(v) && (v.code === e.code || v.code === '#NAME?'))) return v
  }
  throw e
}

function offline(category: string, name: string, sig: string, desc: string, e: ErrorValue): FnSpec & { category: string } {
  return { category, name, sig, desc, kinds: 'a', fn: (_args, ctx) => unavailable(name, e, ctx) }
}

const OFFLINE = [
  offline('Financial', 'STOCKHISTORY', 'STOCKHISTORY(stock, start_date, [end_date], [interval], [headers], [property0], [property1], ...)', 'Retrieves historical data about a financial instrument. (Requires an online data service.)', ERR.BLOCKED),
  offline('Text', 'TRANSLATE', 'TRANSLATE(text, [source_language], [target_language])', 'Translates text from one language to another. (Requires an online translation service.)', ERR.BLOCKED),
  offline('Text', 'DETECTLANGUAGE', 'DETECTLANGUAGE(text)', 'Detects the language of the specified text. (Requires an online translation service.)', ERR.BLOCKED),
  offline('Web', 'COPILOT', 'COPILOT(prompt_part1, [context1], [prompt_part2], [context2], ...)', 'Asks Copilot in Excel to generate a result from a prompt. (Not available in Mythra Ledger: use the Claude panel instead.)', ERR.BLOCKED),
  offline('Web', 'PY', 'PY(python_code, return_type)', 'Runs Python in Excel code. (Requires the Python in Excel cloud service.)', ERR.BLOCKED),
  offline('Lookup & Reference', 'RTD', 'RTD(progID, server, topic1, [topic2], ...)', 'Retrieves real-time data from a program that supports COM automation. (No RTD servers in Mythra Ledger: returns #N/A.)', ERR.NA),
  offline('Cube', 'CUBEKPIMEMBER', 'CUBEKPIMEMBER(connection, kpi_name, kpi_property, [caption])', 'Returns a key performance indicator (KPI) property from an OLAP cube.', ERR.NA),
  offline('Cube', 'CUBEMEMBER', 'CUBEMEMBER(connection, member_expression, [caption])', 'Returns a member or tuple from an OLAP cube.', ERR.NA),
  offline('Cube', 'CUBEMEMBERPROPERTY', 'CUBEMEMBERPROPERTY(connection, member_expression, property)', 'Returns the value of a member property from an OLAP cube.', ERR.NA),
  offline('Cube', 'CUBERANKEDMEMBER', 'CUBERANKEDMEMBER(connection, set_expression, rank, [caption])', 'Returns the nth, or ranked, member in a set from an OLAP cube.', ERR.NA),
  offline('Cube', 'CUBESET', 'CUBESET(connection, set_expression, [caption], [sort_order], [sort_by])', 'Defines a calculated set of members or tuples by sending a set expression to the cube.', ERR.NA),
  offline('Cube', 'CUBESETCOUNT', 'CUBESETCOUNT(set)', 'Returns the number of items in a set from an OLAP cube.', ERR.NA),
  offline('Cube', 'CUBEVALUE', 'CUBEVALUE(connection, [member_expression1], [member_expression2], ...)', 'Returns an aggregated value from an OLAP cube.', ERR.NA)
]

/** Functions that only a Thai, Japanese or Chinese Excel computes: elsewhere Excel shows an error, except for a saved result. */
function regional(category: string, name: string, args: string, desc: string, e: ErrorValue): FnSpec & { category: string } {
  return {
    category,
    name,
    sig: `${name}(${args})`,
    desc,
    fn: (values, ctx) => {
      for (const v of values) if (typeof v === 'string') num(v)
      return unavailable(name, e, ctx)
    }
  }
}

const REGIONAL = [
  regional('Date & Time', 'DATESTRING', 'date', 'Converts a date to text in the Japanese era calendar. (Only in East Asian versions of Excel.)', ERR.NA),
  regional('Text', 'NUMBERSTRING', 'number, type', 'Converts a number to Chinese numerals. (Only in East Asian versions of Excel.)', ERR.NA),
  regional('Date & Time', 'THAIDAYOFWEEK', 'date', 'Returns the Thai name of the day of the week. (Only in Thai versions of Excel.)', ERR.VALUE),
  regional('Date & Time', 'THAIMONTHOFYEAR', 'date', 'Returns the Thai name of the month. (Only in Thai versions of Excel.)', ERR.VALUE),
  regional('Date & Time', 'THAIYEAR', 'date', 'Returns the year in the Buddhist calendar. (Only in Thai versions of Excel.)', ERR.VALUE),
  regional('Text', 'THAIDIGIT', 'number', 'Converts digits to Thai digits. (Only in Thai versions of Excel.)', ERR.VALUE),
  regional('Text', 'THAINUMSOUND', 'number', 'Converts a number to its spoken form in Thai. (Only in Thai versions of Excel.)', ERR.VALUE),
  regional('Text', 'THAINUMSTRING', 'number', 'Converts a number to Thai text. (Only in Thai versions of Excel.)', ERR.VALUE),
  regional('Text', 'THAISTRINGLENGTH', 'text', 'Counts the characters of Thai text. (Only in Thai versions of Excel.)', ERR.VALUE),
  regional('Information', 'ISTHAIDIGIT', 'text', 'Checks for a Thai digit. (Only in Thai versions of Excel.)', ERR.VALUE),
  regional('Math & Trig', 'ROUNDBAHTDOWN', 'number', 'Rounds a number down to 25 satang. (Only in Thai versions of Excel.)', ERR.VALUE),
  regional('Math & Trig', 'ROUNDBAHTUP', 'number', 'Rounds a number up to 25 satang. (Only in Thai versions of Excel.)', ERR.VALUE)
]

for (const spec of [...OFFLINE, ...REGIONAL]) define(spec.category, [spec])

/** What the web answered. Not known yet: `none`, which the engine replaces in a cell that waits. */
function fromWeb(kind: 'text' | 'image', url: string, none: ErrorValue, ctx: Ctx): OnlineAnswer {
  const a = ctx.host.answer?.(onlineKey(kind, url))
  if (a && !('blocked' in a)) return a
  throw a ? ERR.BLOCKED : ctx.host.workbook.online.heard ? ERR.BUSY : none
}

define('Web', [{
  name: 'WEBSERVICE',
  sig: 'WEBSERVICE(url)',
  desc: 'Returns data from a web service on the Internet or intranet. In a workbook you opened, it reads the web once you allow it.',
  online: true,
  fn: ([url], ctx) => {
    const u = webAddress(str(url))
    if (!u) throw ERR.VALUE
    const a = fromWeb('text', u.href, ERR.VALUE, ctx)
    if (!('text' in a) || a.text.length > MAX_ANSWER) throw ERR.VALUE
    return a.text
  }
}])

/** A size of IMAGE in pixels; undefined when it is left out. */
const side = (v: Scalar | undefined): number | undefined => {
  if (v === undefined || v === null) return undefined
  const n = num(v)
  if (n < 1) throw ERR.VALUE
  return n
}
define('Lookup & Reference', [{
  name: 'IMAGE',
  sig: 'IMAGE(source, [alt_text], [sizing], [height], [width])',
  desc: 'Returns an image from a given source (an https address). Sizing: 0 = fit the cell, 1 = fill the cell, 2 = original size, 3 = the height and width given. In a workbook you opened, it reads the web once you allow it.',
  online: true,
  fn: ([source, alt, sizing, height, width], ctx) => {
    const address = str(source).trim(), text = str(alt), how = Math.trunc(num(sizing)), h = side(height), w = side(width)
    if (how < 0 || how > 3 || (how === 3 ? h === undefined && w === undefined : h !== undefined || w !== undefined)) throw ERR.VALUE
    const u = webAddress(address)
    if (!u) throw ERR.VALUE
    if (u.protocol !== 'https:') throw ERR.BLOCKED // (as in Excel)
    const a = fromWeb('image', u.href, ERR.BLOCKED, ctx)
    if (!('image' in a)) throw 'error' in a ? errorFromCode(a.error) ?? ERR.CONNECT : ERR.CONNECT
    return pictureValue({ src: u.href, ...(text ? { alt: text } : {}), sizing: how as 0 | 1 | 2 | 3, ...(h !== undefined ? { height: h } : {}), ...(w !== undefined ? { width: w } : {}) })
  }
}])

/**
 * A field of a linked data type (`A1.Price` is stored as `_FV(A1,"Price")`). The fields are those of
 * the opened file: nothing free and without an account refreshes them.
 */
const field = (name: string): FnSpec => ({
  name,
  sig: `${name}(value, field_name)`,
  desc: 'Returns a field of a linked data type (a stock, a place) in the workbook, as the file has it.',
  kinds: 'ev',
  fn: ([value, what], ctx) => {
    if (isErr(value)) throw value
    if (!isError(value) || !value.data) throw ERR.VALUE
    const v = ctx.host.workbook.preserved?.rich?.fields.get(value.data.vm)?.get(str(what).toLowerCase())
    return v === undefined ? unavailable(name, ERR.VALUE, ctx) : v
  }
})
define('Lookup & Reference', [field('FIELDVALUE'), field('_FV')])

/** Text from XML becomes a number, date or logical value when it reads as one; without text there is #VALUE!. */
function xmlValue(s: string): Scalar {
  const t = s.trim()
  if (t === '') return ERR.VALUE
  if (/^(true|false)$/i.test(t)) return t.length === 4
  return parseNumber(t, US) ?? t
}

define('Web', [
  {
    name: 'FILTERXML',
    sig: 'FILTERXML(xml, xpath)',
    desc: 'Returns specific data from the XML content by using the specified XPath.',
    fn: ([xml, xpath]) => {
      const x = str(xml)
      const p = str(xpath)
      if (x.length > 32767 || !p) throw ERR.VALUE
      let r: ReturnType<typeof evaluateXPath>
      try {
        r = evaluateXPath(parseXml(x), p)
      } catch (e) {
        if (e instanceof XmlError) throw ERR.VALUE
        throw e
      }
      // (only nodes: a number, text or logical value the path gives is #VALUE!)
      if (!Array.isArray(r) || !r.length) throw ERR.VALUE
      const vals = r.map(xmlValue)
      return vals.length === 1 ? vals[0] : Matrix.col(vals)
    }
  }
])
