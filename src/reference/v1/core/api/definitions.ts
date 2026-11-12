import { z } from 'zod'
import { styleSchema } from './schemas'
const operator = z.enum(['between', 'notBetween', 'equal', 'notEqual', 'greaterThan', 'lessThan', 'greaterThanOrEqual', 'lessThanOrEqual'])
export const ruleSchema = z.discriminatedUnion('type', [
  z.object({ type: z.literal('cellIs'), operator, values: z.array(z.string()), style: styleSchema }),
  z.object({ type: z.literal('expression'), formula: z.string(), style: styleSchema }),
  z.object({ type: z.literal('containsText'), operator: z.enum(['contains', 'notContains', 'beginsWith', 'endsWith']), text: z.string(), style: styleSchema }),
  z.object({ type: z.literal('top10'), rank: z.number().positive(), percent: z.boolean().optional(), bottom: z.boolean().optional(), style: styleSchema }),
  z.object({ type: z.literal('aboveAverage'), below: z.boolean().optional(), style: styleSchema }),
  z.object({ type: z.literal('duplicateValues'), unique: z.boolean().optional(), style: styleSchema }),
  z.object({ type: z.literal('blanks'), not: z.boolean().optional(), style: styleSchema }),
  z.object({ type: z.literal('colorScale'), colors: z.array(z.string()).min(2), stops: z.array(z.string()).min(2) }),
  z.object({ type: z.literal('dataBar'), color: z.string(), gradient: z.boolean().optional() }),
  z.object({ type: z.literal('iconSet'), iconSet: z.string(), reverse: z.boolean().optional(), showValue: z.boolean().optional() })
])
export const validationSchema = z.object({ type: z.enum(['any', 'whole', 'decimal', 'list', 'date', 'time', 'textLength', 'custom']), formulas: z.array(z.string()), operator: operator.optional(), allowBlank: z.boolean().optional(), showDropdown: z.boolean().optional(), errorTitle: z.string().optional(), errorMessage: z.string().optional(), errorStyle: z.enum(['stop', 'warning', 'information']).optional(), promptTitle: z.string().optional(), prompt: z.string().optional() })
export const tableSchema = z.object({ name: z.string().regex(/^[A-Za-z_][A-Za-z0-9_]*$/), columns: z.array(z.object({ name: z.string().min(1), totalsFunction: z.string().optional(), totalsFormula: z.string().optional(), calculatedFormula: z.string().optional() })).min(1), headerRow: z.boolean().default(true), totalsRow: z.boolean().default(false), styleName: z.string().optional(), showBandedRows: z.boolean().optional(), showBandedColumns: z.boolean().optional(), showFirstColumn: z.boolean().optional(), showLastColumn: z.boolean().optional() })
const chartType = z.enum(['column', 'bar', 'line', 'area', 'pie', 'doughnut', 'scatter', 'bubble', 'radar', 'stock', 'combo'])
const anchorPoint = z.object({ row: z.number().int().min(0).max(1048575), col: z.number().int().min(0).max(16383), dx: z.number().optional(), dy: z.number().optional() })
export const chartSchema = z.object({ type: chartType, title: z.string().optional(), series: z.array(z.object({ name: z.string().optional(), values: z.string(), categories: z.string().optional(), xValues: z.string().optional(), sizes: z.string().optional(), color: z.string().optional(), chartType: chartType.optional(), secondaryAxis: z.boolean().optional() })).min(1).max(100), anchor: z.object({ from: anchorPoint, to: anchorPoint }), stacked: z.enum(['none', 'stacked', 'percent']).optional(), legend: z.enum(['right', 'left', 'top', 'bottom', 'none']).optional(), xAxisTitle: z.string().optional(), yAxisTitle: z.string().optional(), style: z.record(z.string(), z.unknown()).optional() })
