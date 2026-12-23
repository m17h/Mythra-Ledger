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
- **Functions**: `functions/registry.ts` documents argument kinds (`v` lifted scalar, `e` scalar incl. errors,
  `a` raw value, `r` reference, `l` lazy AST; `a(av)` = repeating group). Implementations may `throw ERR.X`.

## Known gaps

GROUPBY / PIVOTBY / TRIMRANGE, FORECAST.ETS*, AMORLINC/AMORDEGRC, ODD* bond functions, CUBE*, web functions
other than ENCODEURL, and relative references inside defined names (treated as absolute). ACCRINT uses the
simple `par * rate * YEARFRAC` form.
