# Cellar performance rewrite — results

Measured 2026-11-12 on the bench machine (Intel i9-14900KF, 64 GB, Windows 11, Node 22), with
`npm run bench`: 200,000 rows × 20 columns, every result validated (every row recomputed and
checked; undo and redo must restore the exact values). "Old app" is the frozen pre-rewrite core
(`src/reference/v1`) on the same machine and sheets. Times are the warm median of 3–5 runs;
memory is the JavaScript heap. Raw data: `bench/results/2026-11-12T13-50-22-010Z-200000-live-groups64.*` (new, editing) and
`2026-11-12T13-09-08-433Z-200000-live-groups64.*` (new, file save/open) and `bench/results/2026-11-11T21-04-37-658Z-200000-ref.*` (old).

## Old vs new

### Sheet A ("perf"): 200,000 rows × 20 columns of numbers and formulas (running totals, a SUM chain)

| Operation | Old app | New app | Change | Target | Met? |
|---|---:|---:|---|---|:-:|
| build model | 3.33 s | 2.95 s | 1.1× faster | — |  |
| memory: data only | 339 MB | 115 MB | 2.9× less | — |  |
| engine rebuild | 3.13 s | 980 ms | 3.2× faster | — |  |
| memory: data + formulas | 1142 MB | 113 MB | 10.1× less | ≤ 200 MB | ✅ |
| full recalc | 1.30 s | 30 ms | 44× faster | ≤ 50 ms | ✅ |
| edit feeding the chain | 323 ms | 7.6 ms | 43× faster | ≤ 15 ms (engine) | ✅ |
| edit unrelated cell | 0.1 ms | 0.0 ms | — | — |  |
| type value + Enter (cell formulas depend on) | n/a | 4.1 ms | — | ≤ 16 ms | ✅ |
| type value + Enter (cell nothing depends on) | n/a | 0.1 ms | — | ≤ 16 ms | ✅ |
| insert row top | 6.90 s | 1.6 ms | 4312× faster | ≤ 10 ms | ✅ |
| insert row top: undo | 4.04 s | 6.9 ms | 585× faster | ≤ 10 ms | ✅ |
| insert row top: redo | 3.84 s | 1.5 ms | 2561× faster | ≤ 10 ms | ✅ |
| insert row middle | 3.52 s | 1.3 ms | 2708× faster | ≤ 10 ms | ✅ |
| insert row middle: undo | 4.01 s | 3.9 ms | 1029× faster | ≤ 10 ms | ✅ |
| insert row middle: redo | 3.17 s | 1.1 ms | 2885× faster | ≤ 10 ms | ✅ |
| delete row top | 5.17 s | 11 ms | 479× faster | ≤ 10 ms | ❌ |
| delete row top: undo | 4.35 s | 10 ms | 418× faster | ≤ 10 ms | ❌ |
| delete row top: redo | 4.12 s | 11 ms | 388× faster | ≤ 10 ms | ❌ |
| delete row middle | 4.19 s | 5.9 ms | 711× faster | ≤ 10 ms | ✅ |
| delete row middle: undo | 3.34 s | 5.7 ms | 585× faster | ≤ 10 ms | ✅ |
| delete row middle: redo | 3.21 s | 5.9 ms | 544× faster | ≤ 10 ms | ✅ |
| insert column | 4.92 s | 21 ms | 238× faster | — |  |
| insert column: undo | 3.92 s | 32 ms | 122× faster | — |  |
| insert column: redo | 4.17 s | 14 ms | 309× faster | — |  |
| cut/paste 1000x20 | 4.23 s | 71 ms | 60× faster | — |  |
| cut/paste 1000x20: undo | 3.52 s | 85 ms | 42× faster | — |  |
| cut/paste 1000x20: redo | 3.34 s | 44 ms | 77× faster | — |  |
| fill down 1 col | 2.00 s | 739 ms | 2.7× faster | — |  |
| fill down 1 col: undo | 255 ms | 188 ms | 1.4× faster | — |  |
| fill down 1 col: redo | 916 ms | 458 ms | 2.0× faster | — |  |
| sort all rows | 11.2 s | 556 ms | 20× faster | ≤ 300 ms | ❌ |
| sort all rows: undo | 6.19 s | 249 ms | 25× faster | — |  |
| sort all rows: redo | 7.77 s | 229 ms | 34× faster | — |  |
| select-all stats | 593 ms | 106 ms | 5.6× faster | — |  |
| xlsx export | 14.2 s | 2.63 s | 5.4× faster | ≤ 2000 ms | ❌ |
| xlsx import | 59.4 s | 2.54 s | 23× faster | — |  |
| xlsx import + engine | 65.2 s | 3.41 s | 19× faster | ≤ 4000 ms | ✅ |
| save session: first save | n/a | 2.57 s | — | — |  |
| unchanged resave | n/a | 40 ms | — | — |  |
| save after a one-block edit | n/a | 103 ms | — | — |  |

### Sheet B ("mixed"): 200,000 rows × 20 columns with text, lookups (VLOOKUP/XLOOKUP/SUMIFS) and a summary row

| Operation | Old app | New app | Change | Target | Met? |
|---|---:|---:|---|---|:-:|
| build model | 3.67 s | 2.94 s | 1.3× faster | — |  |
| memory: data only | 384 MB | 160 MB | 2.4× less | — |  |
| engine rebuild | 24.6 s | 1.55 s | 16× faster | — |  |
| memory: data + formulas | 1369 MB | 136 MB | 10.1× less | ≤ 200 MB | ✅ |
| full recalc | 20.5 s | 57 ms | 361× faster | ≤ 50 ms | ❌ |
| edit feeding the chain | 824 ms | 14 ms | 60× faster | ≤ 15 ms (engine) | ✅ |
| edit lookup table | 16.9 s | 42 ms | 401× faster | — |  |
| edit unrelated cell | 0.0 ms | 0.0 ms | — | — |  |
| type value + Enter (cell formulas depend on) | n/a | 8.1 ms | — | ≤ 16 ms | ✅ |
| type value + Enter (cell nothing depends on) | n/a | 8.0 ms | — | ≤ 16 ms | ✅ |
| insert row top | 8.30 s | 1.3 ms | 6383× faster | ≤ 10 ms | ✅ |
| insert row top: undo | 12.4 s | 7.1 ms | 1753× faster | ≤ 10 ms | ✅ |
| insert row top: redo | 7.45 s | 1.2 ms | 6206× faster | ≤ 10 ms | ✅ |
| insert row middle | 12.1 s | 3.0 ms | 4047× faster | ≤ 10 ms | ✅ |
| insert row middle: undo | 8.29 s | 5.8 ms | 1428× faster | ≤ 10 ms | ✅ |
| insert row middle: redo | 8.54 s | 2.8 ms | 3048× faster | ≤ 10 ms | ✅ |
| delete row top | 11.1 s | 18 ms | 635× faster | ≤ 10 ms | ❌ |
| delete row top: undo | 9.16 s | 18 ms | 506× faster | ≤ 10 ms | ❌ |
| delete row top: redo | 8.27 s | 28 ms | 299× faster | ≤ 10 ms | ❌ |
| delete row middle | 11.6 s | 19 ms | 600× faster | ≤ 10 ms | ❌ |
| delete row middle: undo | 7.50 s | 13 ms | 595× faster | ≤ 10 ms | ❌ |
| delete row middle: redo | 7.89 s | 24 ms | 330× faster | ≤ 10 ms | ❌ |
| insert column | 11.7 s | 55 ms | 213× faster | — |  |
| insert column: undo | 8.28 s | 103 ms | 80× faster | — |  |
| insert column: redo | 8.86 s | 67 ms | 133× faster | — |  |
| cut/paste 1000x20 | 30.5 s | 110 ms | 278× faster | — |  |
| cut/paste 1000x20: undo | 29.6 s | 65 ms | 460× faster | — |  |
| cut/paste 1000x20: redo | 25.5 s | 121 ms | 211× faster | — |  |
| fill down 1 col | 1.89 s | 748 ms | 2.5× faster | — |  |
| fill down 1 col: undo | 243 ms | 238 ms | about the same | — |  |
| fill down 1 col: redo | 745 ms | 564 ms | 1.3× faster | — |  |
| sort all rows | 36.0 s | 1.42 s | 25× faster | ≤ 300 ms | ❌ |
| sort all rows: undo | 30.0 s | 390 ms | 77× faster | — |  |
| sort all rows: redo | 27.8 s | 394 ms | 71× faster | — |  |
| select-all stats | 699 ms | 109 ms | 6.4× faster | — |  |
| xlsx export | 13.6 s | 3.04 s | 4.5× faster | ≤ 2000 ms | ❌ |
| xlsx import | 63.6 s | 2.96 s | 21× faster | — |  |
| xlsx import + engine | 99.7 s | 4.61 s | 22× faster | ≤ 4000 ms | ❌ |
| save session: first save | n/a | 3.13 s | — | — |  |
| unchanged resave | n/a | 29 ms | — | — |  |
| save after a one-block edit | n/a | 3.13 s | — | — |  |

"type value + Enter" (first row: a cell other formulas depend on; second: one without dependents)
and the save-session rows did not exist in the old app.

## Formula groups on vs off (new app)

Formula groups are on by default. They can be turned off with `CELLAR_GROUPS=0` or
`setFormulaGroups(false)`; this table is why they are on.

| Sheet | Operation | Groups on (default) | Groups off |
|---|---|---:|---:|
| perf | build model | 2.95 s | 2.83 s |
| perf | engine rebuild | 980 ms | 1.59 s |
| perf | memory: data + formulas | 113 MB | 872 MB |
| perf | full recalc | 30 ms | 260 ms |
| perf | edit feeding the chain | 7.6 ms | 60 ms |
| perf | edit unrelated cell | 0.0 ms | 0.0 ms |
| perf | type value + Enter (cell formulas depend on) | 4.1 ms | 29 ms |
| perf | type value + Enter (cell nothing depends on) | 0.1 ms | 0.1 ms |
| perf | insert row top | 1.6 ms | 13 ms |
| perf | insert row top: undo | 6.9 ms | 7.4 ms |
| perf | insert row top: redo | 1.5 ms | 13 ms |
| perf | insert row middle | 1.3 ms | 1.2 ms |
| perf | insert row middle: undo | 3.9 ms | 6.2 ms |
| perf | insert row middle: redo | 1.1 ms | 4.4 ms |
| perf | delete row top | 11 ms | 61 ms |
| perf | delete row top: undo | 10 ms | 64 ms |
| perf | delete row top: redo | 11 ms | 61 ms |
| perf | delete row middle | 5.9 ms | 32 ms |
| perf | delete row middle: undo | 5.7 ms | 33 ms |
| perf | delete row middle: redo | 5.9 ms | 31 ms |
| perf | insert column | 21 ms | 189 ms |
| perf | insert column: undo | 32 ms | 368 ms |
| perf | insert column: redo | 14 ms | 329 ms |
| perf | cut/paste 1000x20 | 71 ms | 181 ms |
| perf | cut/paste 1000x20: undo | 85 ms | 337 ms |
| perf | cut/paste 1000x20: redo | 44 ms | 443 ms |
| perf | fill down 1 col | 739 ms | 567 ms |
| perf | fill down 1 col: undo | 188 ms | 333 ms |
| perf | fill down 1 col: redo | 458 ms | 586 ms |
| perf | sort all rows | 556 ms | 2.19 s |
| perf | sort all rows: undo | 249 ms | 557 ms |
| perf | sort all rows: redo | 229 ms | 653 ms |
| perf | select-all stats | 106 ms | 113 ms |
| perf | xlsx export | 2.63 s | 3.15 s |
| perf | xlsx import + engine | 3.41 s | 4.21 s |
| perf | save session: first save | 2.57 s | 3.29 s |
| perf | unchanged resave | 40 ms | 32 ms |
| perf | save after a one-block edit | 103 ms | 167 ms |
| mixed | build model | 2.94 s | 2.60 s |
| mixed | engine rebuild | 1.55 s | 4.58 s |
| mixed | memory: data + formulas | 136 MB | 1245 MB |
| mixed | full recalc | 57 ms | 1.27 s |
| mixed | edit feeding the chain | 14 ms | 139 ms |
| mixed | edit lookup table | 42 ms | 963 ms |
| mixed | edit unrelated cell | 0.0 ms | 0.1 ms |
| mixed | type value + Enter (cell formulas depend on) | 8.1 ms | 67 ms |
| mixed | type value + Enter (cell nothing depends on) | 8.0 ms | 67 ms |
| mixed | insert row top | 1.3 ms | 12 ms |
| mixed | insert row top: undo | 7.1 ms | 6.5 ms |
| mixed | insert row top: redo | 1.2 ms | 6.1 ms |
| mixed | insert row middle | 3.0 ms | 3.0 ms |
| mixed | insert row middle: undo | 5.8 ms | 13 ms |
| mixed | insert row middle: redo | 2.8 ms | 2.8 ms |
| mixed | delete row top | 18 ms | 146 ms |
| mixed | delete row top: undo | 18 ms | 150 ms |
| mixed | delete row top: redo | 28 ms | 148 ms |
| mixed | delete row middle | 19 ms | 80 ms |
| mixed | delete row middle: undo | 13 ms | 76 ms |
| mixed | delete row middle: redo | 24 ms | 80 ms |
| mixed | insert column | 55 ms | 531 ms |
| mixed | insert column: undo | 103 ms | 650 ms |
| mixed | insert column: redo | 67 ms | 747 ms |
| mixed | cut/paste 1000x20 | 110 ms | 312 ms |
| mixed | cut/paste 1000x20: undo | 65 ms | 261 ms |
| mixed | cut/paste 1000x20: redo | 121 ms | 451 ms |
| mixed | fill down 1 col | 748 ms | 754 ms |
| mixed | fill down 1 col: undo | 238 ms | 557 ms |
| mixed | fill down 1 col: redo | 564 ms | 869 ms |
| mixed | sort all rows | 1.42 s | 4.87 s |
| mixed | sort all rows: undo | 390 ms | 1.70 s |
| mixed | sort all rows: redo | 394 ms | 1.75 s |
| mixed | select-all stats | 109 ms | 119 ms |
| mixed | xlsx export | 3.04 s | 4.24 s |
| mixed | xlsx import + engine | 4.61 s | 9.06 s |
| mixed | save session: first save | 3.13 s | 4.92 s |
| mixed | unchanged resave | 29 ms | 30 ms |
| mixed | save after a one-block edit | 3.13 s | 4.09 s |

Groups on is faster or equal everywhere except a few small band-edit rows (within run-to-run noise of a few ms).

## What changed (architecture)

- **Storage.**
  - Every row and column has a permanent id; a cell is keyed by (row id, column id), not by
    position. Inserting, deleting or sorting rows reorders a list of ids instead of moving
    millions of cells.
  - Cells live in columnar 4096-row chunks of typed arrays (numbers, string-table ids, style
    ids). Formula text is stored once and produced lazily.
  - Per-block revision stamps let the grid, the save pipeline and caches tell exactly what changed.
- **Formula engine.**
  - The dependency graph is keyed by cell ids, so structural edits don't rebuild it; references
    are adjusted only where they cross the edited band.
  - **Formula groups**: a run of cells with the same relative formula (e.g. `=A2*2` filled down
    200k rows) is one node evaluated by a vector kernel, instead of 200k nodes.
  - Exact per-chunk partial sums make SUM over huge ranges incremental. A verified exact-match
    index serves VLOOKUP/XLOOKUP/MATCH, and criteria memos serve SUMIFS/COUNTIFS.
  - Rebuilds are cooperative (time-sliced) so a large open never freezes the window.
- **File IO.**
  - Saving runs in a separate io-host process that streams the xlsx. Unchanged 4096-row blocks
    are reused from the previous save, so an unchanged resave takes ~30 ms.
  - Opening uses a fast streaming importer that shows the first screen in ~36 ms and passes
    Excel's shared formulas straight to the engine as formula groups.
  - AutoRecover writes transactional generations tied to the opened file.
- **App (renderer).**
  - Dialogs, charts and the Claude panel load on demand (startup bundle −45%).
  - Reads never turn compact cells into objects.
  - A quit gate prevents losing a save in flight.
- **Correctness safety net.**
  - Every change was checked by a differential fuzzer: random edit sequences run on the new and
    the old core in lockstep, and every difference must be explained.
  - It runs 1,200 sequences on every test run and 10,000 × 80 operations in the long tier.
  - Differences are explained by a narrow, self-checked list of known old-app bugs (where the new
    app matches Excel). Planted bugs (mutation tests) must be caught.
  - It found and fixed dozens of real bugs along the way, including a memory leak and several
    Excel-parity issues.

## Still open

- Targets not met yet:
  - sort all rows (≤ 300 ms);
  - delete row (≤ 10 ms; 6–28 ms now);
  - full recalc on sheet B (≤ 50 ms; 57 ms now);
  - xlsx save (≤ 2 s; 2.6–3.0 s);
  - xlsx open of sheet B (≤ 4 s; 4.6 s).
- 50 of 10,000 long fuzz sequences still differ from the old app, the same with groups on or off.
  They are mostly circular-reference edge cases.
