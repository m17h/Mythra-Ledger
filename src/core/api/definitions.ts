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
