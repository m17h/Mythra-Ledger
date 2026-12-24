/**
 * Formulas of cells between a file and the model. An ordinary `<f>` uses implicit intersection
 * (engine/intersect.ts): reading puts the "@" in that Excel would show, writing leaves it out again and says
 * which formulas have to be dynamic arrays. Formulas of names, conditional formats, validation and charts are
 * always evaluated as arrays: those need only fileformat.ts.
 *
 * Files of this app from before it knew this hold formulas that were meant as dynamic arrays in ordinary `<f>`:
 * they are read as they are, so the numbers stay what the user saw. How they are told apart:
 *  - the hidden metadata sheet of a file this app wrote last holds inline strings. Excel turns those into shared
 *    strings when it saves: then its numbers are the ones Excel calculated, and Excel's reading is the right one;
 *  - B1 of that sheet carries FORMULA_MARK since formulas are written this way.
 */
import { fromFileFormula } from '../engine/fileformat'
import { fromLegacy, namesEnv, toLegacy, type LegacyEnv } from '../engine/intersect'
import type { DefinedName } from '../model/types'
import type { Workbook } from '../model/workbook'
import { decodeText, tagAttributes } from './fast/xmlText'

export const META_MARKER = 'Cellar metadata v1'
export const FORMULA_MARK = 'formulas: implicit intersection'

/** First row of the metadata sheet. */
export const sidecarStart = (): string => `<row r="1"><c r="A1" t="inlineStr"><is><t>${META_MARKER}</t></is></c><c r="B1" t="inlineStr"><is><t>${FORMULA_MARK}</t></is></c></row>`

/** Whether the start of the metadata sheet's XML says that this app wrote the file last, before it knew "@". */
export function dynamicByDefault(sidecarXml: string): boolean {
  const row = /<row\b[^>]*>([\s\S]*?)<\/row>/.exec(sidecarXml)?.[1] ?? ''
  return /<c\b[^>]*\bt="inlineStr"/.test(row) && row.includes(META_MARKER) && !row.includes(FORMULA_MARK)
}

export type ReadFormula = (text: string) => string

/** The cell formulas of one file. */
export interface FileFormulas {
  /** Reader for a sheet, by its index in the workbook (-1: what belongs to none, such as the columns of tables). */
  read(sheet: number): ReadFormula
  /** The way back, for comparing what is written with what was in the file. */
  write(formula: string): FileFormula
}

export function fileFormulas(workbookXml: string, asTheyAre: boolean): FileFormulas {
  if (asTheyAre) return { read: () => fromFileFormula, write: (text) => ({ text, dynamic: false }) }
  const sheets = new Map([...workbookXml.matchAll(/<((?:[\w.-]+:)?sheet\s[^>]*?)\/?>/g)].map((m, i) => [(tagAttributes(m[1]).name ?? '').toLowerCase(), String(i)]))
  const names = [...workbookXml.matchAll(/<((?:[\w.-]+:)?definedName\s[^>]*)>([^<]*)</g)].map((m) => {
    const a = tagAttributes(m[1])
    return { name: a.name ?? '', formula: fromFileFormula(decodeText(m[2])), scopeSheetId: a.localSheetId }
  })
  const envFor = envs(names, (name) => sheets.get(name.toLowerCase()))
  return {
    read: (sheet) => {
      const env = envFor(String(sheet))
      return (text) => fromLegacy(fromFileFormula(text), env)
    },
    write: (formula) => toLegacy(formula, envFor(''))
  }
}

/** One environment per sheet with names of its own, one for all others (they share what was worked out). */
function envs(names: readonly Pick<DefinedName, 'name' | 'formula' | 'scopeSheetId'>[], sheetOf: (name: string) => string | undefined): (scope: string) => LegacyEnv {
  const made = new Map<string, LegacyEnv>()
  const scoped = new Set(names.map((n) => n.scopeSheetId).filter((s) => s !== undefined))
  return (scope) => {
    const key = scoped.has(scope) ? scope : ''
    let env = made.get(key)
    if (!env) made.set(key, (env = namesEnv(names, key || undefined, sheetOf)))
    return env
  }
}

/** A cell formula for a file: its text, and whether it has to be marked as a dynamic array. */
export interface FileFormula {
  text: string
  dynamic: boolean
}

/**
 * Writer for the cell formulas of a workbook, for the names as they are now. `text` still has the model's
 * form (without implied "@"): toFileFormula makes the final one, which the workers of a save do.
 */
export function modelFormulas(wb: Workbook): (formula: string, sheetId: string) => FileFormula {
  const sheets = new Map(wb.sheets.map((s) => [s.name.toLowerCase(), s.id]))
  const envFor = envs(wb.names.map((n) => ({ ...n })), (name) => sheets.get(name.toLowerCase()))
  let last: string | undefined, env: LegacyEnv | undefined
  return (formula, sheetId) => {
    if (sheetId !== last || !env) env = envFor((last = sheetId))
    return toLegacy(formula, env)
  }
}

