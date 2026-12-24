/** Formatting both binary formats describe the same way: palette, built-in style names, border and pattern numbers, conditional formats. */
import { attrs, colorXml, xmlText, type Color } from './package'

/** Colours 8 to 63 of a workbook that does not define its own. */
const PALETTE = '000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF 800000 008000 000080 808000 800080 008080 C0C0C0 808080 9999FF 993366 FFFFCC CCFFFF 660066 FF8080 0066CC CCCCFF 000080 FF00FF FFFF00 00FFFF 800080 800000 008080 0000FF 00CCFF CCFFFF CCFFCC FFFF99 99CCFF FF99CC CC99FF FFCC99 3366FF 33CCCC 99CC00 FFCC00 FF9900 FF6600 666699 969696 003366 339966 003300 333300 993300 993366 333399 333333'.split(' ')
export class Palette {
  colors = PALETTE.map((c) => 'FF' + c)
  /** Undefined for the automatic colours. */
  color(icv: number): Color | undefined {
    if (icv < 8) return { rgb: 'FF' + PALETTE[icv] }
    const c = this.colors[icv - 8]
    return c ? { rgb: c } : undefined
  }
}

const ACCENTS = Array.from({ length: 6 }, (_, i) => [`Accent${i + 1}`, `20% - Accent${i + 1}`, `40% - Accent${i + 1}`, `60% - Accent${i + 1}`]).flat()
const STYLE_NAMES: Record<number, string> = Object.fromEntries([
  [0, 'Normal'], [3, 'Comma'], [4, 'Currency'], [5, 'Percent'], [6, 'Comma [0]'], [7, 'Currency [0]'], [8, 'Hyperlink'], [9, 'Followed Hyperlink'], [10, 'Note'], [11, 'Warning Text'], [15, 'Title'], [16, 'Heading 1'], [17, 'Heading 2'], [18, 'Heading 3'], [19, 'Heading 4'],
  [20, 'Input'], [21, 'Output'], [22, 'Calculation'], [23, 'Check Cell'], [24, 'Linked Cell'], [25, 'Total'], [26, 'Good'], [27, 'Bad'], [28, 'Neutral'], ...ACCENTS.map((n, i) => [29 + i, n]), [53, 'Explanatory Text']
])
export const styleName = (id: number, level: number): string => (id === 1 || id === 2 ? `${id === 1 ? 'Row' : 'Col'}Level_${level + 1}` : STYLE_NAMES[id] ?? `Style ${id}`)

/** Names of built-in defined names, by their number. */
export const BUILTIN_NAMES = ['Consolidate_Area', 'Auto_Open', 'Auto_Close', 'Extract', 'Database', 'Criteria', 'Print_Area', 'Print_Titles', 'Recorder', 'Data_Form', 'Auto_Activate', 'Auto_Deactivate', 'Sheet_Title', '_FilterDatabase']

export const COMPARE = ['', 'between', 'notBetween', 'equal', 'notEqual', 'greaterThan', 'lessThan', 'greaterThanOrEqual', 'lessThanOrEqual']
export const VALID_TYPES = ['none', 'whole', 'decimal', 'list', 'date', 'time', 'textLength', 'custom']
export const VALID_OPS = ['between', 'notBetween', 'equal', 'notEqual', 'greaterThan', 'lessThan', 'greaterThanOrEqual', 'lessThanOrEqual']
export const ERROR_STYLES = ['stop', 'warning', 'information']
export const ICON_SETS = ['3Arrows', '3ArrowsGray', '3Flags', '3TrafficLights1', '3TrafficLights2', '3Signs', '3Symbols', '3Symbols2', '4Arrows', '4ArrowsGray', '4RedToBlack', '4Rating', '4TrafficLights', '5Arrows', '5ArrowsGray', '5Rating', '5Quarters']
export const POINT_TYPES = ['', 'num', 'min', 'max', 'percent', 'percentile', '', 'formula']

export interface Validation { type: number; style: number; dropdown: boolean; blank: boolean; input: boolean; error: boolean; op: number; titles: [prompt: string, error: string]; texts: [prompt: string, error: string]; formulas: (string | undefined)[]; sqref: string }
export function validationXml(v: Validation): string {
  const [f1, f2] = v.formulas, tx = (s: string) => s || undefined
  return `<dataValidation${attrs({ type: v.type ? VALID_TYPES[v.type] : undefined, errorStyle: v.style ? ERROR_STYLES[v.style] : undefined, operator: v.op ? VALID_OPS[v.op] : undefined, allowBlank: v.blank, showDropDown: !v.dropdown, showInputMessage: v.input, showErrorMessage: v.error, errorTitle: tx(v.titles[1]), error: tx(v.texts[1]), promptTitle: tx(v.titles[0]), prompt: tx(v.texts[0]), sqref: v.sqref })}>${f1 ? `<formula1>${xmlText(f1)}</formula1>` : ''}${f2 ? `<formula2>${xmlText(f2)}</formula2>` : ''}</dataValidation>`
}

/** Point of a colour scale, data bar or icon set. */
export interface Point { type: number; value?: number; formula?: string; above?: boolean }
export const pointXml = (p: Point): string => `<cfvo${attrs({ type: POINT_TYPES[p.type] || 'num', val: p.formula ?? (p.type === 2 || p.type === 3 || p.value === undefined ? undefined : String(p.value)), gte: p.above === false ? '0' : undefined })}/>`
export const scaleXml = (points: Point[], colors: Color[]): string => `<colorScale>${points.map(pointXml).join('')}${colors.map((c) => colorXml('color', c)).join('')}</colorScale>`
export const barXml = (points: Point[], color: Color | undefined, o: { min?: number; max?: number; showValue: boolean }): string => `<dataBar${attrs({ minLength: o.min, maxLength: o.max, showValue: o.showValue ? undefined : '0' })}>${points.map(pointXml).join('')}${colorXml('color', color ?? { rgb: 'FF638EC6' })}</dataBar>`
export const iconsXml = (set: number, points: Point[], o: { reverse: boolean; showValue: boolean }): string => `<iconSet${attrs({ iconSet: set === 3 ? undefined : ICON_SETS[set], reverse: o.reverse, showValue: o.showValue ? undefined : '0' })}>${points.map(pointXml).join('')}</iconSet>`

export interface CfRule { type: 'cellIs' | 'expression'; op: number; formulas: string[]; dxf?: number; priority: number; stop?: boolean; /** Excel's number for the kind of rule made of the formula. */ template?: number; params?: Uint8Array; /** Text looked for, when the file has it by itself. */ word?: string; graphic?: { type: 'colorScale' | 'dataBar' | 'iconSet'; xml: string } }
const PERIODS: Record<number, string> = { 15: 'today', 16: 'tomorrow', 17: 'yesterday', 18: 'last7Days', 19: 'lastMonth', 20: 'nextMonth', 21: 'thisWeek', 22: 'nextWeek', 23: 'lastWeek', 24: 'thisMonth' }
/** Rules made with a formula under the hood get back the kind the user picked. */
export function ruleXml(r: CfRule): string {
  const base = { dxfId: r.dxf === undefined ? undefined : String(r.dxf), priority: r.priority, stopIfTrue: r.stop }, formulas = r.formulas.map((f) => `<formula>${xmlText(f)}</formula>`).join('')
  const rule = (a: Record<string, string | number | boolean | undefined>, body = formulas): string => `<cfRule${attrs({ ...a, ...base })}>${body}</cfRule>`
  if (r.graphic) return `<cfRule type="${r.graphic.type}"${attrs({ priority: r.priority })}>${r.graphic.xml}</cfRule>`
  const p = r.params
  switch (r.template) {
    case 5: if (p && p.length >= 4) return rule({ type: 'top10', percent: !!(p[0] & 2), bottom: !(p[0] & 1), rank: p[1] | (p[2] << 8) }, ''); break
    case 7: return rule({ type: 'uniqueValues' }, '')
    case 27: return rule({ type: 'duplicateValues' }, '')
    case 8: {
      const text = r.word ?? /"((?:[^"]|"")*)"/.exec(r.formulas[0] ?? '')?.[1]?.replace(/""/g, '"'), kind = p ? p[0] | (p[1] << 8) : 0
      if (text !== undefined && kind < 4) return rule({ type: ['containsText', 'notContainsText', 'beginsWith', 'endsWith'][kind], operator: ['containsText', 'notContains', 'beginsWith', 'endsWith'][kind], text })
      break
    }
    case 9: case 10: return rule({ type: r.template === 9 ? 'containsBlanks' : 'notContainsBlanks' })
    case 11: case 12: return rule({ type: r.template === 11 ? 'containsErrors' : 'notContainsErrors' })
    case 25: case 26: case 29: case 30: return rule({ type: 'aboveAverage', aboveAverage: r.template === 26 || r.template === 30 ? '0' : undefined, equalAverage: r.template >= 29, stdDev: p?.[0] || undefined }, '')
  }
  const period = r.template === undefined ? undefined : PERIODS[r.template]
  if (period) return rule({ type: 'timePeriod', timePeriod: period })
  return rule(r.type === 'cellIs' ? { type: 'cellIs', operator: COMPARE[r.op] || 'equal' } : { type: 'expression' })
}
