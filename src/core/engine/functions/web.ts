/**
 * FILTERXML; WEBSERVICE and IMAGE, which read the web through core/online once the user has allowed
 * it; and the functions that need a service nobody offers without an account or key (STOCKHISTORY,
 * TRANSLATE, DETECTLANGUAGE, COPILOT, PY, RTD, CUBE*). Those are recognised names that return the error Excel shows when the service is unavailable — files that use them
 * open without #NAME?. A value cached in the file (computed by Excel) is kept while the formula
 * is unchanged, the way Excel shows the last result until it can reach the service.
 */
import { pictureValue, type ErrorValue } from '../../model/types'
import { MAX_ANSWER, onlineKey, webAddress, type OnlineAnswer } from '../../online'
import type { Ctx } from '../evaluator'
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
for (const spec of OFFLINE) define(spec.category, [spec])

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

/** Text from XML becomes a number when it looks like one (as in Excel). */
function xmlValue(s: string): Scalar {
  const t = s.trim()
  if (t !== '' && /^[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?$/.test(t)) {
    const n = parseNumber(t)
    if (n !== null) return n
  }
  return s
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
      if (Array.isArray(r)) {
        if (!r.length) throw ERR.VALUE
        const vals = r.map(xmlValue)
        return vals.length === 1 ? vals[0] : Matrix.col(vals)
      }
      if (typeof r === 'number' && !isFinite(r)) throw ERR.VALUE
      return r
    }
  }
])
