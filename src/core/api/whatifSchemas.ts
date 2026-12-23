/** Schemas of Claude's What-If, Solver, forecast, Consolidate and Data Analysis tools. */
import { z } from 'zod'

const sheet = z.string().optional().describe('Sheet name; default active sheet')
const range = z.string().describe('A1 range, optionally Sheet!A1:B2')
const cells = z.string().describe('Cells, also several areas separated by commas: B2:B4,D7')
const count = z.number().int().positive()

/** The ids of ANALYSIS_TOOLS and SUBTOTAL_FUNCTIONS (a test compares them); written out so that main loads no commands. */
export const analysisToolIds = [
  'anova1', 'anova2rep', 'anova2', 'correlation', 'covariance', 'descriptive', 'exponential', 'fTest', 'fourier', 'histogram', 'movingAverage', 'random', 'rank', 'regression', 'sampling',
  'tPaired', 'tEqual', 'tUnequal', 'zTest'
] as const
export const consolidateFunctions = ['sum', 'count', 'average', 'max', 'min', 'product', 'countNums', 'stdDev', 'stdDevp', 'var', 'varp'] as const

export const whatifRegistry = {
  goal_seek: {
    description: 'Data > What-If Analysis > Goal Seek: change the constant in changing until the formula in cell gives target, and keep the value (one undo step). When no value is found nothing changes and the closest try is returned. For several cells, limits or a maximum use solver. Not in apply_operations.',
    schema: z.object({ sheet, cell: z.string().describe('The formula cell'), target: z.number(), changing: z.string().describe('The input cell, a constant'), maxIterations: count.max(10000).optional(), maxChange: z.number().positive().optional().describe('How close is close enough; default 0.001') })
  },
  data_table: {
    description: 'Data > What-If Analysis > Data Table: results of a formula for many input values, kept up to date as {=TABLE(row,column)}. range holds the values to try and the formulas. One variable: values down the first column, formulas in the top row from the second column (columnInput); or turned round (rowInput). Two variables: formula in the corner, values in the top row (rowInput) and first column (columnInput). Input cells must be on the same sheet. To remove one, clear its whole result box with clear_range.',
    schema: z.object({ sheet, action: z.enum(['create', 'list']).default('create'), range: range.optional(), rowInput: z.string().optional().describe('Cell that gets the values of the top row'), columnInput: z.string().optional().describe('Cell that gets the values of the first column') })
  },
  scenario: {
    description: 'Data > What-If Analysis > Scenario Manager: named sets of input values on a sheet. add/update (cells and one value per cell, in order: left to right, then down), remove, list, show (puts the values into the cells), merge (from another sheet), summary (report on a new sheet, results = formula cells to compare), pivot (the same as a PivotTable). Not in apply_operations.',
    schema: z.object({
      sheet, action: z.enum(['list', 'add', 'update', 'remove', 'show', 'merge', 'summary', 'pivot']), name: z.string().max(255).optional(), newName: z.string().max(255).optional().describe('update: rename'),
      cells: cells.optional().describe('The changing cells (at most 32 in Excel)'), values: z.array(z.union([z.string(), z.number(), z.boolean(), z.null()])).optional(), comment: z.string().max(255).optional(),
      locked: z.boolean().optional().describe('No changes while the sheet is protected; default true'), hidden: z.boolean().optional(), from: z.string().optional().describe('merge: the other sheet'), results: cells.optional().describe('summary, pivot: the result cells')
    })
  },
  solver: {
    description: 'Solver: find values for the changing cells that make the objective formula largest, smallest or equal to target, within constraints. method: lp (Simplex LP, for linear models: exact, use it when every formula is linear), grg (smooth nonlinear, local optimum; multistart looks for the global one), evolutionary (formulas with jumps, IF or lookups; needs upper and lower bounds). Without objective the model saved with the sheet is solved; action model reads it. Writes the answer unless keep is false, and saves the model. reports adds sheets: answer, sensitivity, limits. Check feasible in the answer: when false nothing is written. Not in apply_operations.',
    schema: z.object({
      sheet, action: z.enum(['solve', 'model']).default('solve'), objective: z.string().optional(), sense: z.enum(['max', 'min', 'value']).default('max'), target: z.number().optional().describe('For sense value'), changing: cells.optional(),
      constraints: z.array(z.object({
        cells, relation: z.enum(['<=', '=', '>=', 'int', 'bin', 'dif']).describe('int: whole numbers, bin: 0 or 1, dif: all different (changing cells only)'), value: z.union([z.number(), z.string()]).optional().describe('Number, cells of the same size, or a formula')
      })).max(500).optional(),
      nonNegative: z.boolean().default(true), method: z.enum(['lp', 'grg', 'evolutionary']).default('grg'),
      options: z.object({
        precision: z.number().positive().max(0.1).optional(), integerTolerance: z.number().min(0).max(1).optional().describe('Fraction; 0 = proven optimum'), maxIterations: count.optional(), maxSubproblems: count.optional(), maxSolutions: count.optional(),
        convergence: z.number().positive().max(1).optional(), derivatives: z.enum(['forward', 'central']).optional(), multistart: z.boolean().optional(), population: count.max(1000).optional(), seed: z.number().int().min(0).optional(), requireBounds: z.boolean().optional(),
        mutationRate: z.number().min(0).max(1).optional(), scaling: z.boolean().optional(), ignoreIntegers: z.boolean().optional()
      }).optional(),
      maxSeconds: z.number().min(1).max(45).default(20), keep: z.boolean().default(true), reports: z.array(z.enum(['answer', 'sensitivity', 'limits'])).optional(), scenario: z.string().max(255).optional().describe('Also save the answer as a scenario with this name')
    })
  },
  forecast_sheet: {
    description: 'Data > Forecast Sheet: a new sheet that continues a time series with exponential smoothing (FORECAST.ETS): a table with the history, forecast and confidence bounds, and a chart. The timeline must have an even step (dates or numbers). Give range (timeline and values side by side) or timeline and values.',
    schema: z.object({
      sheet, range: range.optional(), timeline: range.optional(), values: range.optional(), end: z.union([z.string(), z.number()]).optional().describe('Last date (2026-12-31) or time to forecast'), start: z.union([z.string(), z.number()]).optional().describe('Forecast from here, to compare with the last values'),
      confidence: z.number().gt(0).lt(1).nullable().optional().describe('Default 0.95; null: no bounds'), seasonality: z.number().int().min(0).max(8760).optional().describe('Points per season, 0 or 1 for none; default automatic'),
      missing: z.enum(['interpolate', 'zeros']).optional(), duplicates: z.enum(['average', 'count', 'counta', 'max', 'median', 'min', 'sum']).optional(), statistics: z.boolean().default(false), chart: z.enum(['line', 'column']).default('line')
    })
  },
  consolidate: {
    description: 'Data > Consolidate: combine several ranges (also on other sheets) into one table at the cell given by at: by position, or by matching labels in the top row and/or left column. links writes formulas in an outline instead of values; then the result must be on another sheet than the sources. overwrite only after asking the user. Not in apply_operations.',
    schema: z.object({ sheet, at: z.string().describe('Top-left cell of the result'), sources: z.array(z.string()).min(1).max(250), function: z.enum(consolidateFunctions).default('sum'), topLabels: z.boolean().default(false), leftLabels: z.boolean().default(false), links: z.boolean().default(false), overwrite: z.boolean().default(false) })
  },
  analysis_tool: {
    description: 'Data > Data Analysis (Analysis ToolPak): statistics written as a report on a new sheet, or at output. input is the data (first variable; Y of a regression), input2 the second variable, the X values of a regression, or the bins of a histogram. Results are values: run again after the data changed. random: distribution with parameters [from,to] uniform, [mean,sd] normal, [p] bernoulli, [p,trials] binomial, [lambda] poisson, [from,to,step,repeatEach,repeatAll] patterned, discrete with input2 = values and probabilities. overwrite only after asking the user. Not in apply_operations.',
    schema: z.object({
      sheet, tool: z.enum(analysisToolIds), input: range.optional(), input2: range.optional(), groupedBy: z.enum(['columns', 'rows']).optional(), labels: z.boolean().optional().describe('The first row (or column) holds names'), alpha: z.number().gt(0).lt(1).optional(),
      difference: z.number().optional().describe('t- and z-tests: hypothesized mean difference'), variance1: z.number().positive().optional().describe('zTest: known variance'), variance2: z.number().positive().optional(),
      summary: z.boolean().optional().describe('descriptive; default true'), confidence: z.number().gt(0).lt(100).optional().describe('Percent; descriptive, regression'), largest: count.optional().describe('descriptive: k-th largest'), smallest: count.optional(),
      constantZero: z.boolean().optional(), residuals: z.boolean().optional(), standardized: z.boolean().optional(), residualPlots: z.boolean().optional(), linePlots: z.boolean().optional(), normalPlot: z.boolean().optional(),
      pareto: z.boolean().optional(), cumulative: z.boolean().optional(), chart: z.boolean().optional(), interval: count.optional().describe('movingAverage; default 3'), damping: z.number().min(0).max(1).optional().describe('exponential; default 0.3'), standardErrors: z.boolean().optional(),
      rowsPerSample: count.optional().describe('anova2rep'), distribution: z.enum(['uniform', 'normal', 'bernoulli', 'binomial', 'poisson', 'patterned', 'discrete']).optional(), variables: count.max(1000).optional(), count: count.max(1_000_000).optional(), parameters: z.array(z.number()).max(5).optional(), seed: z.number().int().min(0).optional(),
      period: count.optional().describe('sampling: every n-th value'), samples: count.optional().describe('sampling: this many random values'), inverse: z.boolean().optional().describe('fourier'),
      output: z.string().optional().describe('Top-left cell of the result; default a new sheet'), sheetName: z.string().max(31).optional(), overwrite: z.boolean().default(false)
    })
  }
}
