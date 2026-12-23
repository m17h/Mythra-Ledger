/**
 * Formulas of calculated fields and items. Names of fields / items are replaced by plain variables
 * and the rest is an ordinary formula, evaluated by the workbook's own engine. As in Excel a
 * calculated field works on the SUM of each field it names, and there are no cell references,
 * defined names or arrays.
 */
import type { CellValue } from '../model/types'
import '../engine/functions'
import { Ctx, evalNode, finalizeResult, Scope, type EngineHost } from '../engine/evaluator'
import { FormulaSyntaxError, parseFormula, walk, type Node } from '../engine/parser'
import { Matrix } from '../engine/values'
import { PivotError } from './items'

export interface PivotFormula {
  /** What each variable stands for. */
  names: string[]
  run: (values: CellValue[]) => CellValue
}

/** Something a formula may name: `text` as written, any case. */
export interface PivotName {
  text: string
  /** `Field[Item]` form: the field part ("" = the bare name). */
  field?: string
}

const NOT_ALLOWED = 'References, names, and arrays are not supported in PivotTable formulas.'
const HOST = new Proxy({} as EngineHost, {
  get(_t, key) {
    if (key === 'lookupName' || key === 'findTable' || key === 'tableAt') return () => undefined
    if (key === 'now') return () => Date.now() / 86400000 + 25569
    if (key === 'random') return Math.random
    return undefined
  }
})

const isWord = (ch: string | undefined) => !!ch && /[\p{L}\p{N}_.]/u.test(ch)

/** "'Avg price'" when the name needs quotes in a formula. */
export function quotePivotName(name: string): string {
  return /^[\p{L}_][\p{L}\p{N}_]*$/u.test(name) ? name : `'${name.replace(/'/g, "''")}'`
}

/** Read a quoted or plain name at `i`; null when there is none. */
function readQuoted(text: string, i: number): { name: string; end: number } | null {
  if (text[i] !== "'") return null
  let name = ''
  for (let j = i + 1; j < text.length; j++) {
    if (text[j] === "'") {
      if (text[j + 1] === "'") {
        name += "'"
        j++
        continue
      }
      return { name, end: j + 1 }
    }
    name += text[j]
  }
  return null
}

/**
 * Compile a formula. `known` are the names it may use. For calculated items `itemsOf` lists the
 * items of the field, which may be written as Item, Field[Item] or Field[position].
 */
export function compilePivotFormula(formula: string, known: string[], itemField?: string): PivotFormula {
  const text = formula.trim().replace(/^=/, '')
  if (!text) throw new PivotError('Enter a formula.')
  const lower = known.map((k) => k.toLowerCase())
  // Longest names first, so "Unit price" is not read as "Unit".
  const byLength = lower.map((_, i) => i).sort((a, b) => lower[b].length - lower[a].length)
  const low = text.toLowerCase()
  const names: string[] = []
  const variable = (name: string) => {
    let i = names.findIndex((n) => n.toLowerCase() === name.toLowerCase())
    if (i < 0) i = names.push(name) - 1
    return `pvt_var_${i}_`
  }
  const lookup = (name: string) => {
    const i = lower.indexOf(name.trim().toLowerCase())
    return i < 0 ? undefined : known[i]
  }
  let out = ''
  let i = 0
  const field = itemField?.toLowerCase()
  while (i < text.length) {
    const ch = text[i]
    if (ch === '"') {
      let j = i + 1
      while (j < text.length && !(text[j] === '"' && text[j + 1] !== '"')) j += text[j] === '"' ? 2 : 1
      out += text.slice(i, j + 1)
      i = j + 1
      continue
    }
    if (field !== undefined && !isWord(text[i - 1])) {
      // Field[Item] / 'Field'[Item]
      const q = readQuoted(text, i)
      const head = q ? (q.name.toLowerCase() === field ? q.end : -1) : low.startsWith(field, i) ? i + field.length : -1
      if (head > 0 && text[head] === '[') {
        const inner = readQuoted(text, head + 1)
        const close = text.indexOf(']', inner ? inner.end : head)
        if (close < 0) throw new PivotError('The formula is missing a “]”.')
        const item = inner ? inner.name : text.slice(head + 1, close).trim()
        const hit = lookup(item)
        if (hit === undefined && !/^[+-]?\d+$/.test(item)) throw new PivotError(`“${item}” is not an item of ${itemField}.`)
        out += variable(hit ?? `#${item}`)
        i = close + 1
        continue
      }
    }
    const q = readQuoted(text, i)
    if (q) {
      const hit = lookup(q.name)
      if (hit === undefined) throw new PivotError(`The formula names “${q.name}”, which this PivotTable does not have.`)
      out += variable(hit)
      i = q.end
      continue
    }
    if (isWord(ch) && !isWord(text[i - 1])) {
      const k = byLength.find((n) => lower[n] && low.startsWith(lower[n], i) && !isWord(text[i + lower[n].length]) && text[i + lower[n].length] !== '(')
      // A number is a number even when an item has the same text.
      if (k !== undefined && !/^\d+(\.\d+)?$/.test(lower[k])) {
        out += variable(known[k])
        i += lower[k].length
        continue
      }
      let j = i
      while (isWord(text[j])) j++
      out += text.slice(i, j)
      i = j
      continue
    }
    out += ch
    i++
  }
  let ast: Node
  try {
    ast = parseFormula(out)
  } catch (e) {
    if (e instanceof FormulaSyntaxError) throw new PivotError(`There’s a problem with this formula: ${e.message}`)
    throw e
  }
  walk(ast, (n) => {
    if (n.type === 'ref' || n.type === 'struct' || n.type === 'spill' || n.type === 'array' || n.type === 'union') throw new PivotError(NOT_ALLOWED)
    if (n.type === 'name' && !/^PVT_VAR_\d+_$/.test(n.upper)) throw new PivotError(`The formula names “${n.name}”, which this PivotTable does not have.`)
  })
  return {
    names,
    run: (values) => {
      const scope = new Scope(null)
      names.forEach((_, k) => scope.set(`PVT_VAR_${k}_`, values[k] ?? 0))
      const ctx = new Ctx(HOST, '', 0, 0, scope)
      try {
        const v = finalizeResult(evalNode(ast, ctx), ctx)
        return (v instanceof Matrix ? v.data[0] : v) as CellValue
      } catch (e) {
        if (e && typeof e === 'object' && (e as { type?: string }).type === 'error') return e as CellValue
        throw e
      }
    }
  }
}
