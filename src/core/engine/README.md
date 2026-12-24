# Formula engine (`src/core/engine`)

Pure TypeScript (no DOM / Node APIs). Owned by the engine agent.

## Public API (`@core/engine`)

| Export | Use |
|---|---|
| `createEngine(wb, options?)` | Attach a `FormulaEngine` (sets `wb.engine`) and run a full rebuild + recalc. `options.now` / `options.random` override the clock / RNG (tests). |
| `getEngine(wb)` | The attached `FormulaEngine` (typed, with the extra methods below) or `null`. |
| `listFunctions()` | `{ name, signature, description, category, minArgs, maxArgs, volatile }[]` for autocomplete / Insert Function. |
| `tokenize(formula)` | Lossless tokens with `start`/`end` offsets; `ref` tokens carry `ref` (RefInfo), `range` and `sheet` — for formula-bar colouring and range highlighting. |
| `formulaReferences(formula)` | Just the reference tokens (accepts a leading `=`). |
| `parseFormula` / `tryParse` | AST access; `FormulaSyntaxError` has `.position`. |
| `adjustFormulaText`, `translateFormulaText` | Same as the engine methods, usable without an engine. |
| `numberToText`, `parseNumber` | Excel number↔text coercion. |

`WorkbookEngine` contract (see `model/workbook.ts`): `onChange`, `rebuild`, `recalculate(full?)`,
`adjustFormula`, `translateFormula`, `evaluate`, `validate`. These are own, bound properties.

Extra `FormulaEngine` methods:

- `evaluateRelative(formula, sheetId, anchor, at)` — conditional formatting / data validation: shifts relative refs by `at - anchor`, then evaluates.
- `getCircularReferences()` → `{ sheetId, row, col }[]`
- `getPrecedents(sheetId, row, col)` → `{ sheetId, range }[]` (direct, static) — trace precedents.
- `getDependents(sheetId, row, col)` → `{ sheetId, row, col }[]` (direct) — trace dependents.
- `getSpillRange(sheetId, row, col)` / `getBlockedSpill(...)` — spill border / #SPILL! hint.
- `getParseError(sheetId, row, col)` — syntax error message for a formula cell (cell shows `#NAME?`).
- `formulaCount`, `evaluations` — diagnostics.

`@core/format`: `formatCellValue(value, fmt)` → `{ text, color?, align, fill? }` (`fill` = `*x` repeat char and
insertion index, for accounting formats), `formatValue` (TEXT()), `formatNumber`, `formatGeneral`,
`isDateFormat`, `isTimeFormat`, `BUILTIN_FORMATS` / `builtinFormat(id)`.

## Model conventions

- Spilled values live in `sheet.cells` as cells with `spillParent` (styles preserved). They are computed,
  so `toCellData()` reports them as `value: null`. Engine-owned: never write them yourself.
- Data tables: a legacy array with the formula `TABLE(row,column)`, calculated by `whatif.ts` (a `Substitution` per
  cell of the table, never through the document). `TABLE` cannot be typed as a formula.
- Legacy CSE arrays: `arrayRange` + `formula` on the top-left cell; member cells get values (and `spillParent`
  if they have no formula of their own).
- Formula results of blank become `0` in `cell.value`; `""` stays `""`.
- Syntax-error formulas keep their text and show `#NAME?`.

## Architecture

```
tokenizer.ts   lossless tokens (+ parsed RefInfo)          adjust.ts   token-level ref rewriting
parser.ts      Pratt parser -> AST (Excel precedence)       values.ts   Scalar/Matrix/RefValue/Lambda, coercion
evaluator.ts   AST evaluation, lifting, lambdas, refs       depindex.ts bucketed range index (RangeGroups)
engine.ts      graph, Tarjan-ordered recalc, spills, cycles functions/  one file per category + registry
intersect.ts   implicit intersection ("@") of file formulas functionArgs.ts  what each argument accepts (made by Excel)
```

- **Graph**: each formula is an `FNode`. Precedents are indexed on the target sheet: single cells in
  `cellDeps`, ranges as shared `RangeGroup`s (one per distinct rectangle, bucketed; whole columns are a single
  vertex). Names, tables (`Table[Col]`, `[@Col]`) and 3D refs are expanded statically.
- **Recalc**: changes seed an iterative Tarjan SCC walk over formulas + range groups, marking the reachable
  set dirty and producing a topological order. Reads of dirty cells evaluate them on demand (covers
  INDIRECT/OFFSET and spill growth). Volatile functions are seeded on every recalc. Cyclic SCCs → 0 and
  flagged (or iterated per `wb.props.iterativeCalc`). `calcMode: 'manual'` only evaluates edited formulas
  until `recalculate()`.
- **Rebuilds** happen on structural changes, sheet list / name / workbook-prop changes, sheet renames and
  table edits.
- **Lookups**: exact-match VLOOKUP/HLOOKUP/MATCH/XLOOKUP/XMATCH over references use a cached hash index
  (invalidated by writes or dirtiness inside the area); approximate matches binary-search lazily.
- **Functions**: `functions/registry.ts` documents the argument kinds (`v` scalar lifted over arrays, `x` the same for
  a function that was an add-in once, `a` raw value, `r` reference, `l` lazy AST ...; `a(av)` = repeating group).
  Implementations may `throw ERR.X`. A missing argument, one left empty (`ROUND(1.5,)`) and a blank cell are three
  different things to Excel: see the notes there.

## Implicit intersection (`@`)

The model holds formulas as Excel shows them, and evaluates them as dynamic arrays: `@` is always written out. Excel
files differ: an ordinary `<f>` means "take the cell in my row or column" wherever one value is expected and a range is
given. `intersect.ts` translates both ways, `fromLegacy` (puts `@` in where Excel would show it) and `toLegacy` (leaves it
out again, and says when a formula has to be stored as a dynamic array). Its header has the rules; which argument takes
one value, a range or an array comes from `functionArgs.ts`, which `scripts/excel/make-argument-table.mjs` makes by asking
Excel. A new function needs a line there (run the script; by hand, copy the letters of a function that takes the same).

Formulas of conditional formats, data validation and names always evaluate as arrays, and the first value of an array
counts; they get no `@`. When files are read and written: `core/io/fileFormulas.ts` and the IO README.

## Checked against Excel

| Fixture | Test | Made with |
|---|---|---|
| `fixtures/functions.json`: 15,636 calls of 504 functions with Excel's answers | `functions-excel.test.ts` | `scripts/excel/function-cases.mjs` |
| `fixtures/ets.json`: 1,324 series | `ets-excel.test.ts` | `scripts/excel/ets-cases.mjs` |
| `../io/fixtures/formulas.xlsx`: ordinary, dynamic and CSE formulas in a file | `../io/implicitIntersection.test.ts` | `scripts/excel/oracle.ps1` |

`known` in `functions.json` lists, by reason, the formulas where we differ on purpose or do not know Excel's rule; a formula
there that starts to agree fails the test, so that the list stays true. Volatile functions and those that follow the
regional settings are left out: both change their answers from one PC to the next.

`src/reference/v1` is the engine before all this. `__diff__/v1Functions.ts` corrects what v1 is known to do wrong, in memory,
so that the differential suite still compares everything else.

## FORECAST.ETS

Microsoft says only "AAA exponential smoothing". `functions/ets.ts` was worked out from Excel's answers for several
thousand series. Certain, and the same to the last digits wherever the season agrees:

1. Start: the series is extended to at least 7 values and 3.5 seasons with its mean slope per season; season = mean
   distance from a moving mean over two seasons; trend and level = line through what is left.
2. Recursion with additive errors. The parameters are the best of a fixed list (25 without a season, 39 with one), not an
   optimum: squared one-step errors up to the last h values, plus those of a forecast of these h values.
3. A trend that ends up wandering around zero is replaced by the last value plus the first trend.
4. Statistics are over the last h values; confidence intervals use all one-step errors.

The season is known only in part. A line is taken off, the ends are tapered and the strongest frequency is tested
against the others (short seasons: twice the second strongest; long ones: 2.58 standard deviations above the mean). Before that,
from 11 values on, peaks of the autocorrelation near strong frequencies are accepted from 0.45. Which of several
candidates Excel then prefers is partly guesswork. On 2,550 series never used to find these rules the season agrees in
94%; and there, all else does. Excel rounds the parameters it reports, so of several that fit a series without noise
equally well it may name another one.

Not compared with Excel: 2 to 5 values, a given season longer than half the series.

## Known gaps

CUBE* functions have no cube to ask; what web functions answer is in `docs/ARCHITECTURE.md`. Relative references inside
defined names are treated as absolute. The differences from Excel in single functions are listed in `known` of
`fixtures/functions.json`. A formula Excel refuses to accept (too few columns, a missing argument) gives `#VALUE!` here.
