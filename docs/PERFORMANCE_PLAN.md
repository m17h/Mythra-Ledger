# Cellar performance rewrite — shared plan (all agents read this)

**Goal:** a 200k-row × 20-col sheet with 800k formulas feels identical to a blank sheet.

## Targets (200k × 20, 800k formulas, this dev machine)
| Operation | Today | Target |
|---|---|---|
| Insert / delete row, and their undo | 3.2–6.3 s | ≤ 10 ms (engine + model), no full-sheet scan |
| Edit feeding a 200k chain | 270–450 ms | ≤ 15 ms engine time (≤ 80 ms with fallback evaluator) |
| Full recalc | 1–4 s | ≤ 50 ms for grouped formulas |
| Sort 200k × 20 | 7–8 s blocking | ≤ 300 ms, never blocking input |
| Open (first screen / fully loaded) | ~48 s | ≤ 300 ms / ≤ 4 s |
| Ctrl+S perceived / background | 7–14 s | < 16 ms / ≤ 2 s; unchanged resave ≤ 50 ms |
| AutoRecover | full export | incremental, no visible stall |
| Memory (model + engine) | ~1.2–1.4 GB | ≤ 200 MB |
| Input (typing, scroll, selection) during any of the above | stalls | within one frame |

## Ground rules
1. **Correctness is non-negotiable.** `src/reference/v1/core` is a FROZEN copy of the pre-rewrite core. Never edit it. The differential test suite (owned by the Safety-net agent) runs random op sequences against both and must stay green. Every existing test must stay green.
2. **Compatibility facades first.** Keep the public APIs (`Sheet.getCell/getValue/cells`, `Cell.formula`, `Workbook` transactions/undo, commands, `src/core/api` tools) working while internals change, so renderer, Claude tools and IO keep working. Remove facades only after all callers have fast paths.
3. **Ownership** (edit only your area; small, targeted edits elsewhere; re-read shared files right before editing; never reformat files wholesale):
   - **Storage (Opus `claude`)**: `src/core/model/**`, structural parts of `src/core/commands/**` (insert/delete/move/sort/fill plumbing, `adjustSheetGeometry`).
   - **Engine (Opus `claude-2`)**: `src/core/engine/**`, formula representation (templates/operands, lazy A1 text), dependency graph, recalculation.
   - **IO (Opus `claude-3`)**: `src/core/io/**`, `src/main/io/**`, `src/main/recovery/**`, `src/renderer/src/recovery/**`, `src/renderer/src/files/**`, new IO worker / utilityProcess.
   - **Safety net & perf harness, later DocumentHost (Opus `claude-4`)**: `src/core/__diff__/**`, `bench/**` (perf suite), later the worker/DocumentHost architecture.
   - **UI responsiveness (Sol `openai-2`)**: renderer hot paths (`grid/**`, `state/**`, `toolbar/**`, `statusbar/**`, `analysis/analysisActions.ts`, flash tracking).
   - **Isolation infrastructure (Sol `openai-3`)**: `src/main/index.ts` window/protocol setup, CSP, worker bundling, cross-origin isolation.
4. **Interface contracts between agents** go through the lead. If you need something from another area, message the lead with the exact API you need.
5. **Resource limits (mandatory — several agents running heavy jobs at once froze the user's PC).** Other agents share this machine.
   - Test runs: vitest is capped at 4 workers in every config (`CELLAR_TEST_WORKERS` overrides; never set it higher). While iterating, run only the test files you touched; run the full suite once, at the end. Never run two vitest processes at the same time yourself.
   - Benchmarks: at most 200k rows (`npm run bench`, `bench:quick` preferred while iterating). No 1M-row runs. Bench configs cap heaps at 6 GB and run one file at a time — don't raise that.
   - Long differential tier, the 200k bench and packaged-app/Electron runs are **heavy jobs**: only the agent the lead assigned them to runs them, one at a time, never in the background while you start another.
   - Don't leave background processes running; kill your own test/bench/Electron processes when done.

## Architecture we're building toward
- **Rows/cols have permanent ids** (`Order`: `ids: Int32Array` logical→id, `pos: Int32Array` id→logical). Insert/delete = id ops; cells never move; undo stores ids, not snapshots.
- **Formulas** = shared template (parsed once per R1C1 shape) + per-cell operand vector of id-relative/absolute refs. A1 text is generated on demand (`Cell.formula` lazy getter, cached per structural revision) and for save.
- **Engine graph keyed by physical ids**; ranges by endpoint ids in an interval tree ordered through `pos[id]` (no rebuild on insert). **Formula groups**: a vertical run of same-template cells is one node; dirty propagation by row intervals; compiled kernels over typed columns with interpreter fallback for non-numeric/irregular cells.
- **Columnar storage**: per column, 4096-row chunks of `Uint8` type tags + `Float64` values (string ids for text) + sparse style/formula/exception overlays.
- **IO**: streaming scanner in a worker for open (progressive first screen, cached values trusted, shared formulas → groups); background save in a Node `utilityProcess` with per-block compressed-chunk cache, parallel chunked deflate, atomic write + fsync; AutoRecover = incremental save, later an op journal.
- **Phase 5 (last)**: authoritative document + engine in a DocumentHost worker; renderer keeps a viewport tile cache, optimistic local echo, revisions/epochs; SharedArrayBuffer once cross-origin isolation is in place.

## Sequencing
- Wave 1 (now): Safety net; Storage ids + facade; Engine quick wins (criteria/lookup caches, trust cached values on load, values-changed hook, cooperative rebuild, cheaper cycle detection); IO fast open + background save; UI waste fixes; isolation infra.
- Wave 2: Engine on ids + formula templates/groups/kernels (needs Storage ids); columnar storage; sort/move/fill on new model; IO uses column snapshots; journal AutoRecover.
- Wave 3: DocumentHost worker (Phase 5), viewport tiles, optimistic edits, SAB.
- After each wave: Sol reviewers audit; lead decides fixes; full `npm run verify` + perf suite + in-app check.

## How to run the safety net and benchmarks
**Differential suite** (`src/core/__diff__/`, owner: Safety net). This suite drives the frozen `src/reference/v1/core` and the live `src/core` in lockstep with seeded random op sequences, only through public APIs (Workbook, `createEngine`, commands). After every op it compares the full observable state:
- every cell's formula text, value, resolved style, array range and spill;
- row/col sizes, hidden flags and styles; comments and links;
- all SheetProps (CF, DV, charts, sparklines, pivots, merges, …); defined names;
- undo/redo availability and labels; the command outcome (ok vs thrown message); and swallowed console errors.

A few representation details are normalised away: generated ids, style ids, empty cell objects, merge order and default-valued style parts (empty objects, General number format, general alignment). Errors compare by code, and floats compare within a 1e-9 relative tolerance (finite numbers only).
- **Reference order.** v1 results depend on JS Map insertion order, so before every op REF's `sheet.cells` is canonicalised to row-major order. A second REF side, kept in reverse order, flags order-ambiguous steps; there, either REF result is accepted.
- **Corrected results (2026-11-11 rework).** No class excuses a value on its say-so. A difference on a cell is excused only if live holds the CORRECTED result there: v1's own engine re-evaluates the cell's producing formula (the cell, or the anchor it spills from) with v1's known bugs neutralised (`corrected.ts`), and the result placed at the anchor must give live's anchor value and every spill cell.
  - The neutralisations are temporary instance or class patches: the used extent is raised (clipping), `Matrix.fromRows` keeps blanks blank (#N/A bug), and open-ended references are rewritten.
  - Formulas with open-ended references (A:A, 1:1, also through names and the references INDEX / OFFSET return) follow live's own design rule, which v1 cannot follow. For them the corrected result is the LIVE evaluator re-evaluating afresh, so a stale, corrupted or non-fixpoint stored result does not match.
  - Dependents of excused cells are checked in a fresh v1 clone in which every trusted area and every provenance cell holds live's value (repeated until nothing more is trusted).
  - Cycle seeds count as trusted (0, no spill, as in Excel) only for the cycle classes. Rule 9's "keeps its value" case counts only when the value is unchanged since the previous step.
  - Dynamic targets (OFFSET / INDIRECT with computed arguments) are resolved by evaluating the arguments in both cores. An unresolved target never matches anything.
  - A legacy CSE array member is corrected as a whole array: the array formula is evaluated at the top-left of the box both cores record, and every member must hold the Excel fill (a single row or column repeats, a smaller result pads with #N/A, blanks show 0). A member outside its own recorded box never matches.
  - 3D references (`Sheet1:Sheet3!A1:C5`) count as the same area on every sheet between the two, by tab position, for dependents and seeds.
  - A one-sided cell counts as a value difference only when it holds nothing but a value and/or spill parent, or a style equal to the line style the absent side inherits.
- **Allowlist.** `KNOWN_REFERENCE_BUGS` (`knownReferenceBugs.ts`, every entry lead-approved) names the v1 bug class (seeds and their downstream closure). The corrected-result check decides whether a cell is excused. A step passes only if every difference is explained. Current entries:
  - `v1-explicit-range-clipping`: any formula with an explicit multi-cell range (v1's clip extent at its last evaluation is history-dependent);
  - `v1-blank-in-sort-unique-is-NA` (also TRANSPOSE);
  - `v1-open-ended-clipping-extent`;
  - `v1-spill-blocked-by-formula-cell`;
  - `v1-dynamic-self-reference` and `v1-static-spill-self-circularity`: the formula's own area includes its corrected result box (a spill over its own precedents);
  - `v1-stale-dynamic-reader` and `v1-spurious-circularity`;
  - `v1-normal-does-not-override-line-style` (style and history only) and `v1-cut-drops-inherited-line-style` (approved 2026-11-11: a cut moves the inherited row / column format in Excel and live, not in v1). Both are followed by an immediate resync: v1's clone gets a default-equivalent marker style for live's explicit default (`resync.ts` DEFAULT_MARKER);
  - `v1-stale-after-shrinking-delete`;
  - `v1-stale-reader-of-moved-spill`: any step, including a spilled value rewritten in place;
  - `v1-missed-cycle-through-actual-spill`;
  - `v1-allows-changing-part-of-cse-array` (approved 2026-11-11). An excusable OUTCOME difference: live refuses with exactly "You can't change part of an array." (as Excel does), the cells the op changes partially overlap a live CSE range, and live's state is exactly unchanged. Then every side is resynced. A fill changes its box minus its source row / column (a single row / column is filled from the line before, so all of it changes); an autofill changes its target minus its source (shrinking: the source minus the target).
  - `v1-allows-sorting-over-cse-array` (approved 2026-11-11). The other excusable OUTCOME difference: live refuses a sort with that message (Excel's rule), every CSE array the sort range meets lies wholly inside it, one of them has several cells, live's state is exactly unchanged, and the sort WOULD move one such array's rows. The last is decided without live: v1 sorts a copy of live's state in which each array row carries a unique font tag, and a tag leaving its row means the rows move. Then every side is resynced.
  - `v1-arrayRange-not-moved-by-band-edits` (approved 2026-11-11). Excel and live move a CSE array range with its cells on a row / column insert or delete (and restore it on undo / redo); v1 leaves it where it was. On the band-edited sheet of an insert / delete, or its undo / redo, it explains: an array-range difference where both cores hold the same formula and live's range is exactly v1's moved by the band edit and contains the cell; a value difference on such a member where live holds the corrected result (the formula evaluated at live's box, Excel fill); and cells inside v1's stale box but outside live's (v1 spills or fills its stale box over them), where live holds the corrected result, or the literal that was there before the step. Dependents go through the cascade check. The resync is held back by one op: if the next op is the undo (then the redo) of that band edit, it is compared against v1's own undo / redo first, so live's exact restore is checked (v1's stale range matches again after its undo). Any other op resyncs first. When a stale box covers live content (a literal v1 overwrote, which its undo then loses), the resync is immediate.
  - `v1-cut-whole-cse-array-drops-array` (approved 2026-11-11). A cut whose source fully contains a live CSE array: Excel and live move the array intact (same formula, shifted range, unchanged values), and v1 drops the array range (#SPILL! or a dynamic spill). It explains only value / spill / array-range differences at the destination, plus v1-only spill cells of those anchors.
  - Retired 2026-11-11: `v1-rebuild-spill-conflict-order`, now subsumed by the corrected-result placement check.
  - Added 2026-11-12 (approved; from the first long-tier triage since the (g)/(h) hardening):
    - `v1-spill-into-merged-cells`: Excel and live show #SPILL! when the spill range contains merged cells; v1 spills over them. The corrected placement treats merged cells as blockers too.
    - `v1-stale-3d-reader-after-band-edit`: 3D readers whose span includes the band-edited sheet (engine rule 10), checked by v1 re-evaluation.
    - `v1-paste-values-drops-empty-text`: Paste Values of a "" result writes an empty-text cell in Excel and live, nothing in v1. If the paste writes only such cells, v1 records no undo step; that history difference stays unexcused.
    - `v1-paste-drops-cse-array`: copying a whole CSE array pastes an array formula (Excel, live); v1 pastes loose formulas. Corrected as a whole array at live's box.
    - `v1-rebuild-reads-cse-member-before-array`: after a resync, v1's own rebuild evaluates readers of non-anchor CSE members before the array and never re-runs them.
    - The two paste classes resync right after, like the cut class.
  - Harness fixes (2026-11-12): a pivot "touches" its output area too, and `pivotRefresh` touches every pivot's source and output. A merge's refusal target skips its top-left cell.
  - Added 2026-11-12 (b) (approved; second long-tier triage):
    - `v1-copy-drops-inherited-line-style`: the copy counterpart of the cut class. A paste (all / formats) pastes the source's DISPLAYED format in Excel and live, its own style in v1. When v1's paste then changed nothing, its missing undo step is explained with it.
    - `v1-line-format-drops-inherited-line-style`: formatting a whole row / column patches the style each existing cell DISPLAYS (Excel; live since 2026-11-12, `formatRange`), v1 patches the cell's own style (a spill cell inheriting a bold row loses the bold when its column is filled).
    - `v1-paste-values-drops-empty-text` now also explains v1's missing undo step when its paste wrote nothing (v1's history exactly as before, live's undo label "Paste", a cell difference of the step explained by the entry).
    - These two style classes resync right after, like the cut class.
  - **Displayed-style equivalence** (2026-11-12, approved; a normalization, not a class): a style difference is dropped when both cores DISPLAY the same style at that cell (own, else row, else column; `{}` = Normal), e.g. a spill cell carrying its column's bold vs one inheriting it, or v1's default-equivalent resync marker outside any formatted line. A cell present on one side only is dropped only when it holds nothing but such a style. Normal set on a cell inside a formatted line still differs from inheriting the line style.
  - Harness fixes (2026-11-12 (b)): the band edit tracked for undo / redo survives steps that add no history entry (a no-op fill, an undo with nothing to undo); the CSE refusal checks use a sort's body (below a header row) and the area a paste actually covers (the destination when it tiles the clip, else one clip); provenance knows a single-row fill down / single-column fill right copies the line before it; formula references include the sum range SUMIF / AVERAGEIF actually add (resized to the criteria range); the corrected evaluator's open-ended rewrite still reaches the row / column INDEX picks (INDEX never materialises its reference).

  Each entry has a self-check: its repro must still differ, the entry alone must explain it, and the allowlist must reject unrelated differences.
- **Known live limitations.** `KNOWN_LIVE_LIMITATIONS` lists places where LIVE is documented as not matching Excel. They are checked before every v1 class (none may absorb them), cover values only, and have their own share key. Entry: `live-cycle-through-dynamic-ref-and-spill`: the members of a cycle with both an OFFSET / INDIRECT edge and an edge into a spill (strongly connected components of the reference graph). Their dependents are not covered.
- **Continuity.** A value difference excused at the previous comparison, unchanged since then in both cores (same formula, same values), is excused again only while live still holds the corrected result.
- **Re-derivation.** Differences no entry explains are accepted only if they are all cell values or spills downstream of a cell excused in the same step, and live holds the corrected result there (`v1-cascade-from-known-bug`). A free-standing difference always fails.
- **Provenance and resync.** The harness tracks excused provenance per sequence (`provenance.ts`): literal cells holding copies of excused values (paste, cut, fill, autofill, sort, pivot output, duplicated sheets). Positions follow inserts and deletes; undo / redo restore the set recorded for that document state.
  - A resync (rebuild every side from live's state, `resync.ts`) is allowed only when EVERY unexplained difference is a value / spill difference on such a literal cell, or downstream of one or of a cell excused at that step, with live holding the corrected result.
  - Formula text, literal inputs, styles, history, outcome and console are never resynced away.
  - Before every resync, live's incremental state must equal live rebuilt from the same data. The only allowed difference is an incremental spill-conflict winner that is the cell's owner from before the step. Anything else fails as "live incremental state differs from its own rebuild".
  - An unexplained difference right after a resync fails.
- **Incomplete.** A sequence that cannot be checked to its end is `incomplete` (not a pass, not a mismatch). That happens when the resync budget (8) runs out, or when an op whose own range touches excused data makes the cores differ in something never excused (e.g. sorting by excused keys moves formula text differently). Seed 563 is a known case: live records an empty "Paste" undo step for paste formats over spill children (minor live quirk, left as incomplete). Incompletes are reported and budgeted per reason (`incomplete:history`, `:style`, `:pivot`, `:value`, `:formula`, `:resyncs`, …).
- **Share guard.** The suite fails if an entry's share of excused steps, the resync rate, the incomplete rate or any incomplete reason exceeds 2× the baseline in `knownBugBaseline.ts` (+0.002). That way a real regression can't hide behind a class. A key with no baseline (a new class or a new incomplete reason) must stay under 0.002. Re-baseline only with the lead's OK.
  - **Re-baseline 2026-11-11 (g), approved.** New value = max(fast-tier observed, previous value) × 1.1, with a 0.0002 floor for rare classes. It is based on the FAST TIER ONLY: the long-tier numbers are still to be folded in. Old → new: clipping 0.095 → 0.112, blank-in-sort/unique 0.075 → 0.083, normal-vs-line-style 0.116 → 0.128, open-ended 0.0152 → 0.0168, spill-blocked 0.0093 → 0.0103, dynamic-self-reference 0.0029 → 0.0067, static-spill-self-circularity 0.0002 → 0.0287, live-cycle-through-dynamic-ref-and-spill (new) 0.0028, resyncs 0.0064 → 0.0108, incomplete 0.0008 → 0.0225. Per reason: history 0.0094, style 0.0047, pivot 0.0047, value 0.0029, formula 0.001.
  - **Re-baseline 2026-11-11 (h), approved (CSE keys only, same rule, fast tier only, all 1200 sequences, two identical runs).** arrayRange-not-moved-by-band-edits (new) 0.0045 (observed 0.0040), allows-sorting-over-cse-array (new) 0.0002 (floor), allows-changing-part-of-cse-array 0.0002 → 0.001, resyncs 0.0108 → 0.0148 (one per array-moving band edit), incomplete:resyncs (new reason) 0.001 (seed 448: 7 array-moving band edits plus one line-style resync use up the 8). Every other key is under its (g) value and unchanged.
  - **Re-baseline 2026-11-12 (i), approved rule: long tier folded in.** New value = max(previous, long × 1.1), 0.0002 floor, with the long tier run groups off and groups on at min 2 (40 × 250-seed chunks each). The tree is not clean (108 / 110 mismatches per 10 000). Changes: clipping 0.112 → 0.1372, incomplete 0.0225 → 0.0373; per reason: history 0.0114, pivot 0.005, value 0.0093, formula 0.0014, resyncs 0.005, outcome (new) 0.00091. The five new classes are at the floor.
  - **Re-baseline 2026-11-12 (j), same rule**, after the (b) classes / normalization: long tier groups off and groups on at min 2 (40 × 250-seed chunks each). Mismatches 92 → 50 off, 49 on, 0 groups-on-only. Changes: clipping 0.1372 → 0.1376; per reason: history 0.0115, formula 0.0015, resyncs 0.0054; copy- and line-format-drops-inherited-line-style new at the floor.
  - **Running the long tier.** Run it in chunks (`DIFF_BASE` / `DIFF_SEQS`, 250 each): before the 2026-11-12 leak fix one process grew to 14 GB. `DIFF_BATCH` and `DIFF_MEMLOG=1` (with `NODE_OPTIONS=--expose-gc`) print post-GC memory per batch.
  - Static-spill-self-circularity grew because it absorbed what unverified clipping used to: since the corrected-result rework, a formula whose area includes its own corrected result box is credited to it, and checked, instead of passing silently as clipping. Incompletes grew because the stricter harness stops sequences it used to resync through.
- **Pending live fixes** (`pendingLiveFixes.ts`, temporary). These are fast-tier seeds that fail on LIVE bugs another agent is fixing. The list is EMPTY since 2026-11-11: `cseArrayRange` (23 seeds) was removed once Storage moved CSE ranges with band edits and live refused partial-array edits, sorts that move an array, and typing into any cell of a multi-cell array; the v1 side is the three CSE classes above. (`drift653` was fixed and removed earlier: Engine semantics rule 8.) Pending seeds are not excused. The fast tier skips exactly these seeds (default settings only), and the summary prints which still fail and which now pass. The lead removes entries, and finally the list.
- **Mutation self-tests** (`mutation.test.ts`, in `npm test`, about 1 s). 14 injected live bugs, wrapped around the live commands / engine in the test only, × 3 prefixes (clean; after `A1=SORT(E7:H8)`; after pasting excused values). Every one must be KILLED as a mismatch. The bugs:
  - insert-row text off by one, stale value after a delete, missing dependent recalc, wrong spill owner;
  - an unrelated literal changed to 777, SUMIF cache invalidation off, criteria numeric tolerance 0, memo key collision;
  - SUM(J:J) and SUM(J10:J99) corrupted, an unrelated INDIRECT corrupted, a whole formula cell deleted;
  - corrupted readers of an excused spill and of pasted excused values.
- **Coverage.** The generator injects scenarios from separate random streams, so existing seeds keep their sequences:
  - formula-template runs and line-style combos;
  - criteria aggregates (SUMIFS / COUNTIFS / AVERAGEIFS / MAXIFS / MINIFS) and lookup search modes (XLOOKUP / XMATCH / MATCH / approximate VLOOKUP);
  - 3D references; tables with structured references;
  - 63/64/65-row runs; 4090–4100-row runs crossing the 4096-row block, with sort / insert / delete across it (0.5% of sequences);
  - large sparse ranges;
  - fixtures (CF, DV, chart, sparklines, pivot, note, hyperlink, CSE array) before an insert / delete and its undo / redo.

  The `[diff] coverage` line reports ops compared / generated per op family.
- The `[diff] …` summary line reports ambiguity, per-entry hits, resyncs, incompletes by reason and ops compared; `[diff] coverage` lists ops compared / generated per op family.
- `npx vitest run src/core/__diff__`: fast tier (1200 sequences × ~65 ops, about 30 s when green) plus the mutation self-tests. It is also part of `npm test`, so it must stay green.
- `npm run test:diff:long`: long tier (10 000 × ~110 ops). Run it before handing a wave to review, with groups off, on (`CELLAR_GROUPS=1`) and on at minimum 2 (`CELLAR_GROUP_MIN=2`).
- `DIFF_SEED=<n> npx vitest run src/core/__diff__`: replay one seed and print its ops. `DIFF_SEQS`, `DIFF_STEPS` and `DIFF_BASE` override the count, length and first seed. `DIFF_FINGERPRINT=<file>` writes one line per seed (outcome, step, hits, resyncs, first diffs), so two runs can be compared with `cmp`.
- **Determinism (checked 2026-11-11).** Results do not depend on run order or on state shared between batches: all 1200 seeds give identical fingerprints forward and in reverse in one process, and two full runs give identical fingerprints. The process-wide parse caches (100 000 entries) are far from full in a run (about 8k live and 14k v1 formulas), and the cooperative (time-sliced) rebuild only runs on importer load hints, which the harness never sets. Other agents editing core sources DURING a run can make it mix two versions of the code, so failures that do not reproduce are possible: the summary now prints `[diff] WARNING: … core source file(s) changed while this run was in progress` when any core source file is newer than the test process. Re-run before reading anything into such a run.
- On a mismatch the failing sequence is shrunk and printed as a ready-to-paste test using `expectSameBehaviour([...])` from `src/core/__diff__/harness.ts`. Paste it next to your code as a regression test.
- If the reference and live cores are both wrong, that is a product bug: report it to the lead and don't "fix" the reference. If a failure comes from nondeterminism, fix the harness.

**Perf suite** (`bench/perf/`). It runs two scenarios, `perf` and `mixed`, through the public API and compares the results with the targets above (✅/❌):
- `perf`: A:P numbers, Q:T same-row formulas, and T as a running-total chain.
- `mixed`: a running total, row `SUM(A:P)`, `VLOOKUP` into a 1000-row table, `SUMIF` copied down, and a column-totals row.

| Command | What it runs |
|---|---|
| `npm run bench` | 200k × 20 against the live core (about 10 min) |
| `npm run bench -- --quick` (or `bench:quick`) | 40k rows against the live core (about 100 s) |
| `npm run bench -- --status` (or `bench:status`) | 40k rows, no xlsx, one run per op, nothing saved (about 55 s); run it often |
| `npm run bench -- --baseline` (or `bench:baseline`) | the frozen v1 core; combine with `--quick` |
| `CELLAR_GROUPS=1 CELLAR_GROUP_MIN=2 npx vitest run src/core/__diff__` (or `npm run test:diff:long`) | the fast tier with formula groups on; at the default minimum of 64 no group forms on the suite's small sheets |
| `npm run bench -- --io-only` | only build, engine and the xlsx rows (200k: about 6 min) |

- Options: `--rows N`, `--scenarios perf,mixed`, `--no-io`, `--io-only`, `--io-pool`, `--no-save`. The env equivalents are `BENCH_ROWS`, `BENCH_SCENARIOS`, `BENCH_SKIP_IO=1`, `BENCH_ONLY_IO=1`, `BENCH_IO_POOL=1`, `BENCH_NO_SAVE=1`, `BENCH_MAX_RUNS` (caps the warm repetitions), `BENCH_REPS` (warm repetitions of cheap ops, default 5) and `BENCH_CORE=ref`. `CELLAR_GROUPS` / `CELLAR_GROUP_MIN` are recorded with the results, and the file name gets a `-groupsN` suffix.
- **Bench v2 (2026-11-11).** Every op runs once COLD, then a FIXED number of WARM repetitions (cheap ops 5, structural cycles 3, whole-sheet ops 1). The table shows the warm median, the cold time, min–max and IQR; the JSON keeps every raw sample and the standard deviation.
- **Validation (outside the timed regions; any failure or thrown error fails the suite).** `bench/perf/validate.ts` checks EVERY row of the sheet against its formulas after each op, final totals included. The running-total chain must be `#REF!` below a deleted row, as in Excel, and is not checked after a sort, which moves its relative formulas. Ops that move data (insert column, cut / paste) are checked cell by cell against the shifted pre-op values. Undo must restore the exact pre-op values and redo the exact post-op values (a fingerprint of every used cell). The xlsx round trips are checked at every row next to each 4096-row block boundary, at the first and last rows, and on a stride over the rest.
- **Saves.** Besides the one-shot app path, a persistent save session (one `SaveMirror` + one io-host `HostState`, as in a running app) measures the first save, an unchanged resave (target ≤ 50 ms), and a save after a one-block edit (reopened and checked).
- xlsx rows: `xlsx export` and `xlsx import + engine` measure the paths the app uses (`bench/perf/appIo.ts`). Save is `beginHostSave` (lean writer) → io-host `buildHostZip` → `atomicWrite`, in one process. Open is `importXlsxFast` → trusted-cache hint → `createEngine`, scanning inline where the app scans in a worker. Block XML renders inline unless `--io-pool` uses the io-host worker pool from the built `out/main/ioXmlWorker.js` (`npm run build` first). The `(classic)` rows are ExcelJS `exportXlsx` / `importXlsx`, v1's only path, so the v1 column compares the app path with v1's classic one. The fast open is checked against the saved workbook (cell counts and a sample of values) before its time is reported.
- The v1 baselines are recorded in `bench/results/*-200000-ref.*` and `*-40000-ref.*` (2026-11-11).
- Output: a Markdown table on stdout, plus `bench/results/<timestamp>-<rows>-<core>.json` and `.md`.
- The "v1 ms" column is the latest v1 baseline run with the same row count.
- Timings are wall-clock for the whole command, with the `engine.onChange` share shown separately.
- Memory rows report the post-GC V8 heap, external memory (of which ArrayBuffers) and RSS deltas separately. With `--io-pool`, the io-host XML workers' heap gets its own row. xlsx peak memory is a sampled heap high-water mark.
- Run benchmarks on an otherwise idle machine; parallel test runs skew the numbers.

## Storage API (owner: Storage agent)
Status: implemented in `src/core/model/{order,sheet,workbook,blockKeys}.ts`: ids, the columnar
typed store, permutation sort, and the incremental-save and bulk-load APIs.

**Ids.** Every row and column of a sheet has a permanent integer id. It never changes while the
line exists and is never reused. A fresh sheet is the identity (id === logical index) and allocates
nothing until its first structural edit.
- `sheet.rows`, `sheet.cols`: `Order` objects (`order.ts`).
  - `order.id(i)`: id of logical line `i`. O(1).
  - `order.pos(id)`: logical index, or `-1` when the line is off the sheet (deleted, or pushed off
    the end by an insert; its data is held by the undo entry and comes back on undo). O(1).
  - `order.view()`: Int32Array logical→id, read-only. `order.slice(a, b)` copies a range.
  - `order.isIdentity`, `order.idLimit` (all ids are `< idLimit`; size id-indexed arrays with it).
  - `order.revision`: bumped on every order change, including undo/redo.
- Shorthands: `sheet.rowId(r)`, `sheet.rowPos(id)`, `sheet.colId(c)`, `sheet.colPos(id)`,
  `sheet.orderRevision` (changes whenever either order changes). Free functions with the same
  names, taking `(sheet, …)`, are exported from `model/sheet.ts`.
- Physical cell key: `physKey(rowId, colId) = rowId * PHYS_COLS + colId` (`PHYS_COLS = 2^22`).
  Exact as a double. Use this to key engine graphs.
- Id capacity: `order.capacity` is `PHYS_COLS` for columns and 2^31 − 1 for rows, so keys never
  collide; `order.allocate` throws `IdSpaceError` past it. `insertBand`/`deleteBand` check before
  recording. Commands call `wb.reserveIds(sheetId, axis, count)` before their transaction: when
  the ids ran out and nothing holds old ones (empty history, no transaction) it runs `compactIds`;
  otherwise it throws `IdSpaceError` ("save, close and reopen") before anything changes.
- Coordinates are validated before storage is touched: `setCell`/`setCellStyleId`/notes/links
  and line setters throw `RangeError` off the sheet (cellKey(0, MAX_COLS) would alias A2);
  `insertLines`/`removeLines`/`loadColumns`/`loadCells` check before taking or writing anything.
- Formula references should store ids (relative refs as id + current-pos delta at use time; absolute
  refs as ids). A range is its two endpoint ids, ordered through `pos`. A ref whose id has `pos === -1`
  is `#REF!`.

**Structural edits.** `Workbook.insertBand/deleteBand` are order edits: no cell is copied or
re-keyed, and undo replays the id edit. The `StructuralChange` entries in `ChangeSet.structural`
for `insert*`/`delete*` now carry `ids: Int32Array`, the inserted or removed line ids in logical
order. As before, undo/redo ChangeSets carry the forward change object; use `cs.origin` for the
direction.
**Formula takeover hook:** for now `commands.adjustAllFormulas` still rewrites formula text through
`engine.adjustFormula`. When the engine keys formulas on ids, it implements
`WorkbookEngine.adjustCellFormulas?(change): boolean`; returning `true` tells commands to skip the
per-cell text rewrite (CF/DV/charts/names are still adjusted as text).

**Reading cells.**
- `sheet.cells` stays a `Map<cellKey(row, col), Cell>` view with logical keys (`get/set/delete/has/size`).
  Iteration order is now **logical row-major** (it used to be Map insertion order).
- Physical: `sheet.cells.getById(rid, cid)`, `setById`, `deleteById`, `rowSizeById(rid)`, `columnSizeById(cid)`.
- Column walk in logical row order: `sheet.cells.forEachInColumn(col, (row, cell) => …, r1?, r2?)`.
  It walks chunks directly when rows were never reordered; otherwise it does a row walk or a sort,
  whichever is cheaper. `sheet.cells.columnCells(col, r1?, r2?)` is the lazy generator version
  (`cellsInRange` over one column uses it: the first cell comes without walking the column).
- `sheet.cells.bounds()` / `usedRange()`: exact and O(1) amortized. Deleting edge cells or lines
  narrows the box by walking empty lines, not by scanning cells.
- `rowHeights`, `colWidths`, `rowStyles`, `colStyles` (`LineMap`), `hiddenRows`, `hiddenCols` (`LineSet`),
  `comments`, `hyperlinks` (`CellKeyedMap`) are logical-index views stored under ids, with `getById`/`hasId`.

**Columnar store.** Each column is split into 4096-row-id chunks. A chunk holds Uint8 type tags,
Float64 values (numbers, booleans, string ids into a per-sheet `StringTable`), Int32 style ids, and
`Cell` objects only for formulas, spills, errors and CSE arrays.
- `cells.get(key)` / `sheet.getCell` return a **stable, mutable** object. A typed slot is promoted
  to an object on first `get`, so code that mutates cells keeps working (engine spill writes, xlsx
  import). Every promotion costs memory. Storing the object already in a slot back into it keeps it
  an object (its holders keep its identity); sorts move objects as themselves.
- Non-promoting reads: `cells.peek(key)` (a snapshot: never mutate it),
  `cells.valueAt(row, col)`, `cells.styleIdOf(row, col)`. `sheet.getValue` and `sheet.styleIdAt`
  use these. Iteration, `cellsInRange` and `forEachInColumn` yield read-only views: snapshots for
  typed cells (writes to them change nothing), the stored object otherwise. `Workbook.setCell`,
  clipboard snapshots, fills and sort keys read through these, so a no-op write promotes nothing.
- Style id 0 means "no own style" in typed and object slots alike (`styleIdOf` returns undefined).
- `''` is data: an empty-text cell exists (ISBLANK FALSE, COUNTA counts it). Only `null` clears;
  pass null (parseInput('') gives null) when a write means "empty".
- Strings of typed cells live in a per-sheet `StringTable`, compacted in place (mark live ids,
  renumber, rewrite) once it doubles; columns detached into undo history are rewritten too.
- **Engine:** read through `peek`/`valueAt`, not `get`, and write results with
  `cells.writeValue(key, value)`. Mutating objects directly works, but it promotes cells and is
  invisible to `blockRevision`; call `cells.noteWrite(key)` if you mutate.

**Lazy formula text (engine-owned).** `wb.setFormulaProvider({ revision(sheet), text(sheet, key), textMany?(sheet, keys) } | null)`.
- Each formula cell keeps its last text plus the provider revision it was produced at.
- Every read through the store checks staleness: `get`/`getCell`, `peek`, iteration,
  `cellsInRange`, `forEachInColumn`, `readSlots` and `snapshotBlock`. The check is one
  `revision()` call plus one number comparison. When the revision moved, the store calls
  `text(sheet, logicalKey)` (`snapshotBlock` batches stale cells through `textMany`), caches the
  result and stamps the cell.
- A formula written through `setCell` (or moved by a sort) is stamped as current.
- Replacing the provider object forgets every stamp (-1): stamps belong to one provider.
- With `null` (the default) the text is exactly what was written.
- Holders of a Cell object see its text as of when they got it; re-read it from the store after a
  revision bump.
- With the provider set and `adjustCellFormulas` returning true, structural edits record no
  formula text at all: undo is the id edit only.

**Explicit default style.** `wb.styles.explicitDefault()` is a style id whose style is the default
but which is set ON the cell, so it overrides row and column styles (Excel's s="0" inside a
formatted column). `intern({})` never returns it. `wb.ownStyleId(sheet, row, col, id)` maps 0 to it
where a row or column style reaches the cell; `setCellStyleId`, Clear Formats, fill, paste and cut
use it on the source cell's effective style (clipboard snapshots carry effective style ids).
Importers should do the same for a present cell element with style 0. Interned styles are deeply
frozen (`FrozenStyle`, including the default and the sentinel): merge and intern to change one.
Clear Formats over more than 1M positions inside formatted rows/columns (not whole lines) is
refused with an error before anything changes.

**Legacy (CSE) array ranges follow band edits (2026-11-11).** `cell.arrayRange` stays a plain
logical RangeAddress, but the store registers every stored cell that has one, with its slot and the
line ids of its range's corners (`CellMap.arrayCells`). After every `insertLines` / `removeLines`
(band edits and their undo / redo) `syncArrayRanges` re-derives each range from those ids, assigning
a new object (never mutating one in place: history snapshots may share it), so ranges move with
their cells and come back exactly. `sheet.arrayRanges()` lists them without a scan. Commands refuse
with "You can't change part of an array." before anything changes: an insert strictly inside an
array's rows / columns, a delete of some but not all of them (`assertBandKeepsArrays`), and a sort
over part of an array or one that would move a whole array's rows (`assertSortKeepsArrays`).

**Drag rows / columns.** `commands.moveLines(wb, sheetId, axis, from, count, to)`: one undo step
composed of insert, move and delete, so references follow the moved lines. It needs `count` free
lines at the end of the sheet (see "Deferred: moveBand").

### Deferred: moveBand
Status: agreed, deferred until the Engine agent has room. The insert → move → delete composition
needs free lines at the sheet's end, so a move at capacity (data in the last lines) or to the very
end is refused, and it costs a full insert + delete. The primitive:
- **Storage.** `Workbook.moveBand(sheetId, axis, from, count, to)` = `Order.move(from, count, to)`
  (it exists). Cells, sizes, styles, hidden flags, notes and links travel with their ids: no data
  moves, no room is needed, O(lines) for the order arrays. Undo is the inverse move. Bands from
  min(from, to) on get new block revisions. No new ids are issued.
- **StructuralChange:** `{ kind: 'moveRows' | 'moveCols', sheetId, from, count, to, ids: Int32Array }`
  (`to` as in `Order.move`: where the block's first line lands after it is taken out; `ids` the
  moved line ids in logical order). Undo/redo ChangeSets carry the forward object, as for bands.
- **Engine contract.**
  (a) `adjustCellFormulas(change)` returns true and applies an id-graph step: references to moved
  cells follow them (they are ids already); a range keeps its endpoint lines and re-derives through
  `pos`, so a line moved out of its middle shrinks it and one moved into it grows it (Excel's cut +
  Insert Cut Cells). Spill extents, scan bounds and range groups follow like a band step.
  (b) `adjustFormula(text, sheetId, change)` implements the same rule for text (CF, validation,
  charts, names, sparklines; formulas on other sheets referring to this one).
  (c) StepLog records for the step so undo / redo restore texts exactly, as for band steps.
- **Commands.** `moveLines` becomes `moveBand` + `adjustSheetGeometry` for moves (merges, CF/DV
  ranges, tables, filters, print areas, groups, freeze by the same endpoint rule) +
  `adjustAllFormulas` + pivots; differential ops for moves at the end of the sheet.

**Cut/paste re-pointing.** If the engine implements
`formulaCellsReferencing(sheetId, range) → { sheetId, keys }[] | null`, a `moveRange` rewrites only
the formulas that reference the source or the overwritten destination, plus the moved formulas.
Otherwise (or on null) it falls back to the full scan.

**Undo memory.** `wb.maxHistoryBytes` (default 128 MB) bounds the undo plus redo history alongside
`maxHistory` (500 steps), dropping the oldest steps and always keeping the latest. Ops report
approximate sizes (`Op.bytes`; cell edits count their text, band edits their taken cells and text,
formula rewrites their text, permutations their flags, a deleted sheet everything it holds, props
and names their payload); `wb.historySize` reads the total. `transactInto` merges into the step it
continues before trimming.
`wb.compactIds()` renumbers ids densely (it needs an empty history: after load or `clearHistory`)
and emits a sheet-list change so the engine rebuilds. Loads already start from identity orders.

**Sort / block moves.** `Workbook.permuteRows(sheetId, top, c1, c2, perm, translate?)` is one undo op
with exactly the per-cell `setCell` semantics of the old sort. It permutes raw typed slots (no Cell
objects), moves plain and formula objects as themselves (formulas get the translated text and are
re-stamped; a cached value survives only where the same formula already was), and keeps one flags
byte per slot plus the exceptional data (kept copies, rebuilt spill cells, changed formula text).
Call `engine.sortTranslator` before it (it reads group positions). For large blocks `ChangeSet.cells.get(sheetId)` is a
`BlockKeySet`: a `Set<number>` view over the change flags, iterating in the old marking order
(row-major forward, reversed on undo).

**Incremental save / bulk load (IO).**
- `sheet.blockRevision(block)` covers logical rows [block·4096, +4096) and `Sheet.BLOCKS` = 256.
  It is bumped by every store or removal in the band, by `writeValue`/`noteWrite`, by in-place
  formula rewrites (`adjustFormulasInPlace` and its undo), and by structural edits (bands ≥ the
  edited row; all bands for column edits). When the formula provider's revision moved, every band
  that may hold formulas (its last snapshot had some, or it was written since) gets a new revision
  too, so a block cache never reuses stale formula text.
- `sheet.snapshotBlock(block)` returns a `BlockSnapshot`: `keys` (Int32,
  (row - base)·MAX_COLS + col, row-major), `tags` (`SNAP_NUM/STR/TRUE/FALSE/NULL/ERR`), `nums`
  (the number, or an index into `strings`), `styles`, `formulas`, `flags`
  (`SNAP_SPILLED`, `SNAP_ARRAY` + `arrays`), and `revision`.
- `sheet.loadColumns(rowStart, [{ col, tags, nums?, strs?, styles?, formulas? }])`,
  `sheet.loadCells(keys, cells)` and `wb.bulkLoadCells(sheetId, keys, cells)` (fresh workbooks
  only) bulk-load with no undo closures or events; the caller rebuilds the engine.

## Engine semantics (owner: Engine agent)
Rules the rewrite engine follows where v1 depended on evaluation or cell-insertion order. They
match Excel, give the same result whether a sheet is calculated incrementally or rebuilt, and do
not depend on the order the cells were entered. Tests: `src/core/engine/orderindependence.test.ts`.
1. **Explicit ranges are never clipped.** `SORT(E7:H8)`, `A1:A5*2` and `OFFSET(..., 3, 2)` materialise at
   their full size (blank cells included), as in Excel.
2. **Open-ended ranges clip to their own last used cell.** These are `A:A`, `1:1`, and anything
   running to the sheet's last row or column, such as `A2:A1048576`. A materialised open-ended range
   ends at the last used row inside its own columns, or the last used column inside its own rows.
   Spilled values count, and the range never ends before its first row or column. That end is a
   function of the range's contents, so the dependency graph already captures it: no global "used
   extent" grows during evaluation, and no fixpoint is needed. A spill can only feed its own size
   through a real circular reference.
   - Blank-skipping aggregates (SUM, COUNT, MAX, SUMIF, lookups) never materialise. They scan only
     up to the sheet's used bounds, whatever range they are given (O(used cells), not O(range size)).
3. **Blank source cells in array functions are blank.** They are not #N/A. `SORT/SORTBY/UNIQUE/FILTER`
   (via `Matrix.fromRows`) output them as 0, as Excel does. Only ragged rows are padded with #N/A.
4. **Spill conflicts: the existing spill keeps its cells.** When a newly entered, moved or
   recalculated anchor wants cells another anchor already spills into, it shows `#SPILL!` and the
   existing spill stays (Excel). This also holds through rebuilds during the session (names,
   sheets, recalc): the spill owners recorded in the cells before the rebuild keep their cells.
   Only a rebuild with no prior spill in the contested cells (e.g. a file without cached spills)
   decides deterministically: the anchor first in (row, column) order wins and a later anchor that
   spilled first is displaced and re-run. When a spill shrinks or disappears, anchors blocked over
   the released cells are re-run.
5. **A spill onto a cell its own evaluation read is a circular reference.** The formula evaluates to 0,
   with no spill and the circular flag set (Excel and v1 agree). Examples: `=SEQUENCE(4)>=B9` in B8, or
   `=OFFSET(B3,1,1,3,2)` in C6, whose result covers C6:D8. It is decided by the cells actually read
   (so `=INDEX(A5:B9,1)` in A9, which reads only row 5, spills normally). v1 instead read its own
   stale value and spilled, which is a known REF bug class. A spill into one of the formula's own
   open-ended precedents (rule 2) is circular only when the evaluation consulted an extent (an
   open-ended range's end, used bounds, a lookup / criteria cache): `=INDEX(E:G,4)` in C2 never
   looks at E:G's end and spills E4:G4 over C2:E2 (Excel; fixed 2026-11-12, seed 100730).
6. **Cycles evaluate their members inside one detection window.** In the non-iterative case every
   member is zeroed, even members a dynamic reader (OFFSET/INDIRECT) evaluated earlier, out of order.
   Values that readers saw before the zeroing are recomputed, and OFFSET/INDIRECT formulas re-read
   in every later spill round.
7. **Rebuilds create nodes in (sheet, row, col) order**, whatever order the cell store iterates in.
8. **Only actual spills create dependencies and cycles.** An anchor that does not spill (circular
   through its own intended area, #SPILL!, blocked) contributes no spill cells, so readers of its
   would-be area see the cells' real contents and are not circular through it (Excel).
   - A cycle through an anchor's ACTUAL spill (B13 `=3.22/SORT(7:9)` reads E9, and E9 reads F14,
     a cell of B13's spill: seed 653) makes the anchor and its readers on the cycle circular (0,
     flagged, no spill), like any cycle. The zeroed anchor keeps its would-be box as graph edges
     (`FNode.cycSpill`), so a later recalculation of either side (e.g. a volatile OFFSET among the
     anchor's inputs) evaluates them together in one cycle window. That window runs the members a
     second time when one of them spills there, so the cycle is decided by the cells actually read
     whichever member ran first, and growth rects of that transient spill are dropped. Before
     this, the anchor alone re-ran, spilled and re-created the cycle on every round until the
     25-round cap, leaving history-dependent state. The box is cleared whenever the anchor
     computes outside such a window. A rule-5 anchor (circular through its own intended area,
     `circSpill`) adds no such edges: its would-be readers stay off its cycle (seed 604).
9. **A cycle through a computed reference** (OFFSET / INDIRECT), found when an on-demand read hits
   a formula being computed, makes every formula on it, from that formula up to the reader, circular
   (0, flagged), as in Excel and v1. A formula that reads only itself through OFFSET / INDIRECT
   (`=SUM(OFFSET(B1,0,0,4,1))` in B3, `=INDIRECT("C3")+1` in C3) is circular too: 0 and flagged,
   whatever it held before (v1 instead read its own stale value: the `v1-dynamic-self-reference`
   class). A hop through a spill stays the known limitation below.
10. **3D references** (`Sheet1:Sheet3!A1:C5`) are positional on every sheet of the span: a band edit
   on one sheet adjusts neither their text nor the cells they read (Excel adjusts them only for an
   edit covering every sheet of the span, which Cellar's commands never make). Their precedents
   are fixed-position range groups, so the formula recalculates when that sheet's contents shift.
11. **Legacy (CSE) arrays.** Every cell of the array holds the formula and `arrayRange`; the cell at
   the range's top-left is the anchor (the only node), the others render the anchor's text.
   - `arrayRange` moves with band edits as in Excel (2026-11-11, Storage): `CellMap.syncArrayRanges`
     (model/sheet.ts) re-derives every range from its four corner line ids after each insert /
     delete and their undo / redo, so no orphan members arise from band edits. Band edits on a
     sheet with CSE cells still fall back to a full engine rebuild (`hasCse`).
   - Commands refuse "You can't change part of an array." before anything changes
     (commands/arrays.ts): an insert strictly inside an array, a delete or sort of part of one,
     paste / cut / move over part of one, and content edits to part of one (typing into a member
     other than the anchor, `setRangeInputs` / clear contents / fill / Ctrl+Enter / Replace All
     over part). Editing the anchor cell, or the whole array, is allowed; formatting part of an
     array is allowed and keeps the array. v1 accepts the content edits, which the diff harness
     excuses as `v1-allows-changing-part-of-cse-array`.
   - A formula of its own inside an array's box that is no longer a member (written over one by
     a path that bypasses the commands) keeps its own value: the anchor writes only the cells that
     are still members (`writeArray`, seed 134), as a rebuild does.

Known limitation: a cycle that runs through both a dynamic reference (OFFSET/INDIRECT) and a spill
is invisible to the static graph. Its result can still depend on history, which Excel would
report as a circular reference.

Lookup and criteria caches (`src/core/engine/rangecache.ts`) never change a result. They are
verified against plain scans in `rangecache.test.ts`.

## AutoRecover journal format (owner: IO agent)
This is the contract for anything that produces AutoRecover journals: the renderer today
(`src/renderer/src/recovery/autorecover.ts`) and the DocumentHost worker when the flag is on.
- **Code:**
  - `src/core/io/journal.ts` is pure TS and safe to use in a worker. It provides
    `journalRecords`, `encodeRecords`, `decodeJournal`, `applyJournal`, `JournalStyles` and the
    limits below.
  - Main's side is `src/main/recovery/{index,store}.ts`.
- **Tests:**
  - `src/core/io/journal.test.ts`
  - `src/renderer/src/recovery/journal-flow.test.ts` (end to end through the real
    `RecoveryStore` and io-host core)

**Model.** A recovery entry is a *base* plus an append-only journal, and recovery = base +
`applyJournal`, then a normal engine build. There are two kinds of base:
- **file:** the user's saved `.xlsx`. Main records SHA-256 of the bytes actually opened (or
  successfully saved), verifies that identity when the journal starts, and refuses to replay
  if the file changed since. A path alone is not authority to start a journal.
- **snapshot:** an incremental io-host save into the AutoRecover folder (`recovery:save-host`).
  A snapshot starts a new generation with an empty journal; the journal then restarts from it.

**Transactional storage.** `<id>.json` is an atomic manifest selecting a UUID generation.
Its base and journal are `<id>.g-<uuid>.xlsx` / `.journal`. First write and sync the new
generation, then atomically replace and directory-sync the manifest, then collect the old
generation. An interrupted commit therefore selects either the old base plus its journal or
the new base plus its journal, never a mixed pair. Existing `<id>.xlsx` / `.journal` entries
are read directly and migrated by copying before manifest publication; originals remain until
commit. A sync error after rename is indeterminate and must not be reported as durable success.
Directory sync is unavailable on Windows; macOS uses ordinary fsync, not F_FULLFSYNC.

**Records** are JSON lines, one record per line, UTF-8, `\n`-terminated. A torn final line is
ignored on read. Records are *state-based*: each carries the cell's resulting user data after the
transaction, not the operation. Replaying them in order reproduces the document, including undo
and redo, which commit ordinary change sets.
- `{"t":"s","i":<styleId>,"v":<CellStyle>,"d"?:1}` defines a style once, before its first use.
  - `i` is the producer's style id, valid only within this journal.
  - `d:1` marks the explicit-default (Normal on the cell) sentinel; replay maps it to
    `wb.styles.explicitDefault()` and ignores `v`.
  - Id 0 is always the default and is never written.
- `{"t":"c","s":<sheet name>,"k":<row*16384+col>,...}` sets one cell. Sheets are addressed by
  name, not id. Optional fields:
  - `v` is the value (number, string, boolean, null, or `{"type":"error","code":…}`);
  - `f` is the formula text (as stored, no `=`);
  - `a` is the array range (`RangeAddress`);
  - `y` is the style id;
  - `n` is the note (`Comment`);
  - `l` is the hyperlink;
  - `x:1` means the cell is gone (no value, style or formula).

  `n` and `l` are always written as the current state: absent means none.

**When to journal and when to snapshot.** `journalRecords` returns null, meaning the producer
must take a snapshot instead, for:
- structural changes (insert or delete, sheet list, names, sheet properties, sizes);
- a change set touching more than `JOURNAL_MAX_CELLS` (50 000) cells, such as a sort, fill or
  clear over a big table.

On null, the producer drops its unsent text, sets "needs snapshot", and records nothing more until
the snapshot is written. It also switches to a snapshot when unsent text would exceed
`JOURNAL_BUFFER_CHARS` (8 MB), or once the journal holds more than 8 MB (compaction).
An append failure (including a partially persisted batch) also invalidates continuation:
discard unsent journal text, roll back the producer's acknowledged style-definition set, and
require a fresh snapshot before any more appends. Main rejects continuation of a failed append.

Before the first journal batch the entry needs a base:
- a clean document with a saved `.xlsx` journals onto that file;
- any other document (new, CSV, recovered) takes a snapshot first.

A document that is still loading is never journaled.

**IPC** (renderer → main; main validates every message):
- `recovery:journal(text, meta, fileBase?)` appends one batch and fsyncs it.
  - `meta` is `{ path, title }`.
  - `fileBase` is set only on the first batch of a file-based journal. It must equal
    `meta.path`, be absolute, and end in `.xlsx`.
  - `text` must be a string of at most `JOURNAL_MAX_BATCH_CHARS` (64 M UTF-16 units).
    Anything else is rejected with `Invalid journal batch (<n> chars, limit <m>)`.
- `recovery:save-host(request, meta)` writes a snapshot. `request` is the same request a background
  save sends; main picks the destination. This is the flag-off path: the request is copied
  through `ipcRenderer.invoke`.
- **Snapshot over the direct io-host port** (flag on: the worker sends the blocks itself, so the
  ~20 MB request never touches the UI thread or main):
  1. `recovery:approve-snapshot(meta) → { token: string } | null` (preload:
     `window.api.recovery.approveSnapshot(meta)`).
     - Main reserves a staging file for this window's AutoRecover entry. Then it approves exactly one
       io-host write to it, like `files:approve-host-save`:
       - the token is a random UUID and single-use;
       - it is bound to the calling window (the port main brokered for that window);
       - it expires 120 s after approval if unused.
       - once started, a separate ten-minute watchdog replaces the unused-token timer;
         expiry terminates the io-host and waits for exit before releasing staging files.
     - `null` means no io-host is available; fall back to `recovery:save-host`.
  2. On the window's io-host port (the one `files:io-port` delivers; it may be transferred into
     the worker), send `{ type: 'save', id, token, request }`, the same message as a port file
     save. `request` is the `HostSaveRequestData` from the host's `SaveMirror`.
     - Post it with no transfer list. The port object itself can be transferred into the
       worker, but Electron's cross-process ports silently drop messages that transfer
       ArrayBuffers.
     - The data is serialised once, in the sending thread (the worker).
     - Wait for the `ack`; without one within ~5 s, treat the port as broken
       (`ioPort.ts` does this).
     - The io-host validates it exactly as a normal save (`validRendererSave`), writes the staging
       file and replies on the port with `{ type: 'ack' }`, then `saved` or `failed` (`code`
       `missing` means resend every block).
     - A wrong window, a spent or expired token, or an invalid request fails the snapshot at once.
  3. When the io-host reports the write done, main commits it in the entry's queue, exactly as
     `recovery:save-host` does:
     - the synced staging file becomes a fresh generation base, then the atomic manifest
       selects that generation and its initially empty journal;
     - the previous base and journal stay intact until manifest publication is durable;
     - a snapshot is never added to recent files.
  4. `recovery:snapshot-done(token) → { savedAt: number } | { error: { code, message } }`
     (preload: `window.api.recovery.snapshotDone(token)`) resolves once that commit finished.
     - Error codes: `denied`, `failed`, `timeout` (never sent), `crashed` (io-host exited),
       `unknown` (not this window's token).
     - **Await it before sending more `recovery:journal` batches.** Changes made after the
       snapshot was captured are buffered meanwhile; batches sent before the commit would be
       superseded by it. On an error, mark the journal "needs snapshot" and retry later, as the
       renderer does.

The renderer sends about once a second. One batch is a whole number of records.

**DocumentHost port notes.**
- Run `journalRecords` and `encodeRecords` in the worker on the host's own change sets, with one
  `JournalStyles` per document. Reset it whenever a snapshot restarts the journal.
- Only text crosses to the UI and main.
- Keep the snapshot rules above. Snapshots use `HostSaveRequestData` from the host's `SaveMirror`
  (`saveSnapshot` already exists).
- Recovery (`loadRecovered`) replays with `applyJournal` on the importing side, so the format must
  not change.

## DocumentHost (Phase 5, owner: DocumentHost agent)
Status: behind a flag, **default OFF** (round 2 complete; see "Remaining" for the flip). With the flag off nothing changes: the
renderer owns the Workbook exactly as before.

**Flag.** Any of: env `CELLAR_DOCHOST=1` (main appends `?dochost=1` to the renderer URL),
`?dochost=1` on the URL, or File › Options › Advanced › "Run document in background thread
(experimental)" (`useSettings().docHost`, read when a window starts). Read once per window by
`src/renderer/src/host/flag.ts`; it never switches under an open document.

**Ownership.** The DocumentHost worker (`src/renderer/src/host/documentHost.worker.ts`, logic in
`hostCore.ts`, pure and unit-tested in-process in `host/host.test.ts`) owns the authoritative
Workbook, engine, undo history, commands, ChangeSets, Claude tool execution (`executeTool`) and
save snapshots (`beginHostSave` with a host-side `SaveMirror`). The UI thread holds a **view
replica** (`host/viewWorkbook.ts`). It is a `Workbook` subclass whose sheets (`ViewSheet`) contain
only the cells of the tiles the UI has cached. Everything else is mirrored exactly: the sheet
list and props, styles (same ids; the replica's style table refuses new styles), names, workbook
props, row and column sizes/styles/hidden flags, comments, hyperlinks, used range, stored cell
count and history state. Read-only UI surfaces keep working against the replica unchanged: the
canvas renderer, ribbon state, formula bar, name box, and dialogs that read props.

**How UI commands reach the host.** UI code imports the command modules through `host/cmd.ts`
(`cmd`, `fillCmd`, `printCmd`, `findCmd`, `objectsCmd`, `sparklinesCmd`, `filterCmd`). They have the
same functions and signatures as `@core/commands` and co. With an ordinary Workbook (flag off)
every call goes straight to the real function. With the replica a call is *probed*: the real
function runs against the replica until its first mutation. There the replica throws `PROBE`
from `transact` / a mutation method, before anything has changed, and the whole outermost call
is recorded as `[module, name, ...args]` instead. Sheets travel by id. A UI-level
`wb.transact(label, fn)` / `withoutHistory(fn)` on the replica runs `fn` in recording mode and
sends every recorded call as ONE `batch` (one undo step with that label on the host). Workbook
mutation methods called directly by UI code (`setCellStyleId`, `setSheetProp`, …) are recorded
the same way. Read-only command calls just return their result from the replica. Operations that
must *read* the whole sheet before writing (data region, header detection, duplicates, text to
columns, format as table, filter detection, add/duplicate sheet) are named doc ops in
`host/docOps.ts`, invoked through `runDocOp` in `commands/actions.ts`: locally and synchronously
with the flag off, on the host with it on, so both paths share one implementation. Anything
the replica cannot route throws `HostRoutingError` ("isn't available yet while the document runs
in a background thread"). A command that hasn't been migrated therefore fails loudly instead of
diverging.

**Protocol** (`host/protocol.ts`; one dedicated module worker; request/response RPC from
`workers/rpc.ts` plus a push channel; tile ArrayBuffers and save blocks are transferred):
- Requests: `load {kind:'new'|'xlsx'|'csv', bytes}`, `viewport {sheetId, rects[]}` (tile rects: the
  scrolling pane plus frozen rows/cols), `tiles {sheetId, keys, evict?}`,
  `batch {cmdId, label, origin, history, calls, sheetId, selection}`, `op {cmdId, name, arg, …}`,
  `undo`/`redo {cmdId}`, `query {name, arg, …}`, `tool {cmdId, tool, args, dirty, …}`, `save`,
  `saveDone {jobId, commit, invalidate}`. Every request carries the document `epoch`. The host
  rejects requests for an older epoch, and the client drops replies and pushes for one.
- Commits are pushed **before** the reply of the request that caused them:
  `commit {epoch, revision, cmdId, origin, label, structural, change, meta, tiles[], stale[]}`.
  - `meta` holds only what changed: sheet metas (props, line data and annotations only when
    touched), styles appended since the client's count, names and props, sheet order. It always
    includes the history state `{canUndo, canRedo, undoLabel, redoLabel, token}`; tokens are
    numbered, and the replica maps each number to a stable object, so `historyToken` save-point
    tracking is unchanged.
  - `change` is the ChangeSet without its heavy parts (cell keys capped at 20k). The replica
    republishes it, so `useDoc` listeners and `onDocChange` hooks see normal ChangeSets.
  - `tiles` are the dirty tiles inside the UI's viewport, encoded right away. Dirty means
    ChangeSet cells + `engine.onValuesChanged` keys. A structural, layout or props change, or any
    change on a sheet with conditional formats, dirties the whole sheet.
  - `stale` lists other dirty tiles the client holds; the client refetches them only when shown.
  - On a structural edit the client also drops the sheet's off-screen tiles, so the visible area
    swaps in one frame. Engine results produced outside a commit (async rebuild) are pushed the
    same way.
- Tiles are 64 rows × 32 cols, sparse: `idx: Uint16Array`, `tags: Uint8Array`, `nums: Float64Array`,
  `styles: Int32Array`, a string table, sparse formula text / array range / spill parent, and
  sparse **conditional-format results computed on the host** (`CfEvaluator` against the whole
  sheet; the renderer uses `TileCfEvaluator`). Values are formatted on the UI: formatting the
  visible cells is cheap, and display text would multiply tile size and change with zoom.
- Backpressure: the grid reports its viewport each frame (a no-op unless the tile set changed),
  with one tile row of prefetch above and below. At most 4 tile requests of 6 tiles each are in
  flight, built from the *current* viewport when sent. A tile older than the cached one is
  dropped. The tile cache is an LRU of 192 tiles (≈400k cells). Evicting a tile deletes its cells
  from the replica and tells the host with the next request.
- Queries (`DOC_QUERIES`): `edge` (Ctrl+arrows), `region` (Ctrl+A), `dataRegion`, `header`,
  `stats` (status bar), `guessSum`, `validationList`, `checkValidation`, `validateFormula`,
  `liveContext` (Claude), `find`, `exportCsv`, `evaluate`, `evaluateMany`, `countFilled`,
  `rowValues`, `sortSetup`, `chartData`, `chartFromRange`, `recommendChartType`,
  `autofitColumns`, `autofitRows`, `spellCells`, `docStats`, `fillExtent`; host-side specials
  `copy` (clipboard snapshot kept on the host, see below), `exportXlsx` and `sheetLines`.
- `call {module, name, args}` runs a whitelisted read-only function (`HOST_MODULES`: find/replace,
  filter distinct values, goal seek, flash fill, pivot builders, …) on the host's real Workbook and
  returns its serialised result. Arguments are revived on the host (sheet ids → sheets, clip refs →
  the host's clipboard snapshot).
- Claude: `claude/executor.ts` forwards approved tool calls as `tool`. The result carries the
  selection and active sheet; a tool that replaces the workbook bumps the epoch (`reset` with
  `replaced`). One tool call is still one undo step.
- Save (`host/ioRoute.ts`): the UI hands its io-host `MessagePort` to the worker once
  (`ioPort`, transferred; `files/ioPort.ts` `detachIoPort`, re-attached after an io-host restart
  via `onIoHostExit`). For each save the UI asks main for a window-bound, expiring destination
  token (`files:approve-host-save`, or `recovery:approve-snapshot` for AutoRecover) and sends
  `saveToIo {token}`. The worker snapshots (`beginHostSave` + its `SaveMirror`), posts
  `{type:'save', id, token, request}` with **no transfer list** (Electron's cross-process ports
  drop messages that transfer ArrayBuffers), and treats 5 s without an `ack` as a broken port. The
  worker never chooses paths; the io-host validates exactly as before. Block buffers never touch
  the UI thread. If the port is unavailable the old path is used: `save` → request back to the UI →
  IPC. With the flag on the classic in-renderer export is refused (the replica is partial).
- Clipboard: `copy` stores a snapshot of the source range on the host and returns the
  system-clipboard text/HTML plus a clip ref (`{__hostClip, h, w, sourceSheetId, source}`); paste
  is the `pasteClip` doc op against that snapshot, so off-screen cells copy correctly.
- Open: `load` streams `progress` pushes (read-only `loadingState`, status bar); Esc sends
  `cancelLoad` and the host restores the previous document. Row/column line data travels as typed
  pairs; `reset` carries only the first visible sheet's lines, other sheets are fetched on first
  show (`sheetLines`, `linesPending`).

**Optimistic echo.** A recorded `setCellInput` / `fillSelectionInput` / clear-contents writes the
parsed value into the replica at once (a formula keeps its old value until the result arrives),
and the selection moves immediately. The echo is re-applied over any tile that arrives before the
command's commit. The commit for that `cmdId` drops it and installs the authoritative tile; a
failed command refetches the tile.

**Flag-off guarantee.** With the flag off, `hostFor(wb)` is null everywhere, the wrappers call
straight through, and `runDocOp` runs the same functions synchronously. The whole suite runs in
that mode.

**Round 2: everything that computed from the replica now goes through the host.**
- Copy/cut/paste including the system clipboard text and the internal snapshot, Find/Replace,
  spelling scan (`spellCells`), chart series data (`chartData`) and sparkline series (encoded in
  tiles), print/PDF pagination (`withRanges` hydrates each page) and the print preview, autofit
  (the host returns the candidate texts, the UI measures them), fill-handle double-click
  (`fillExtent`), filter-menu values, pivot dialogs and the Fields pane, Goal Seek, Flash Fill,
  Insert Function preview (`evaluateMany`), merge/overwrite checks (`countFilled`), Backstage
  statistics (`docStats`), CSV export, recovered-file open, and CF statistics / data bars / colour
  scales (computed against the whole sheet on the host and carried in tiles).
- Maybe-async helpers (`host/route.ts`): `docQuery`, `docOp`, `docCall`, `after`, `withRanges`.
  With the flag off (or in the in-process test transport) they settle synchronously, so flag-off
  behaviour is unchanged. UI hooks: `useDocValue` (async value with an initial placeholder) and
  `useHydrated(wb, sheetId, ranges)` (pins the tiles a dialog reads, e.g. the chart and sort
  dialogs, up to 1024 rows).

**AutoRecover with the flag on.** Journaling runs in the worker on the authoritative change sets,
calling `journalRecords` / `encodeRecords` from `core/io/journal.ts` directly with the same
limits. There is one `JournalStyles` per document, reset at each snapshot. The text rides on the
`commit` push and is attached to the replica's ChangeSet (`journalTextOf`), and
`recovery/autorecover.ts` buffers and flushes it exactly like the in-renderer path. Snapshots come
from the host's `SaveMirror`:
- Preferred: `recovery:approve-snapshot` → `saveToIo` over the worker's port →
  `recovery:snapshot-done(token)`. Journal batches stay buffered until `snapshotDone` resolves,
  because the commit switches to a fresh journal generation. A null approval (no io-host) falls back to the
  next path.
- Fallback: the `save` snapshot goes back to the UI and on to `saveHost` over IPC.
- Capture point: the host bumps a journal generation at every reset and stamps it on each
  commit's journal text and on the snapshot reply. While a snapshot is in flight the UI holds
  incoming journal text. When the snapshot reports its generation, the UI drops older text,
  which is already inside the snapshot (so a structural edit is never replayed twice), and
  buffers the rest.
- Recovered files open through the host (`load` with `journal`, replayed with `applyJournal`).

**Test mode.** `npm run test:dochost` (`vitest.dochost.config.ts`, `CELLAR_DOCHOST=1`) runs the
renderer suite with an in-process HostCore (`fullSync`) and a full-mirror client: every UI command
goes through recording, the protocol and the host. Tests that exercise renderer-only internals are
`skipIf(docHostEnabled())`, and each has a flag-on variant (e.g.
`recovery/journal-flow.host.test.ts`). End-to-end: `npx electron bench/dochost/e2e.mjs` (with and
without `CELLAR_DOCHOST=1`) runs 12 scenarios in the built app: edits and recalculation,
copy/cut/paste, insert/undo, sort/undo, fill 2000 rows, Ctrl+Down, chart, Find All off screen,
print preview, AutoRecover. Both modes pass 12/12.

**Paint.** Tiles arriving while scrolling are installed under a 3 ms per-frame budget, visible
tiles first (`INSTALL_BUDGET_MS` in `host/client.ts`). The worst input event in the typing phase
dropped from 32 ms to 24 ms, of which 3 ms is script. Cached tile bitmaps were not needed at these
numbers.

**Startup crash (exit 143).** It did not reproduce in 34 flag-on launches: 25 with early
resize/polling at 100–1700 ms and 9 more with the dirty-token fix reverted. In the original
event the GPU process, the network service and the renderer all exited together with 143
(SIGTERM). Renderer code cannot cause that; it points to the harness or the OS terminating the
app.

**Measured** (built app, `bench/dochost/run.mjs`, the 200k × 20 bench file, 800k formulas,
20 MB; AutoRecover on). Each phase records rAF gaps, `longtask` entries (≥ 50 ms) and Event
Timing entries (≥ 16 ms); scrolling runs during every structural/sort/fill phase. Flag off vs flag
on, same build:
| Phase | long tasks (max) off | long tasks on | worst frame gap off / on | worst input event off / on (script) |
|---|---|---|---|---|
| scroll 90 × 600 px | 0 | 0 | 11 / 9 ms | – |
| typing 10 values + Enter | 1 (221 ms) | **0** | 229 / 8 ms | 232 (222) / 24 (3) ms |
| shift+↓ × 40 | 0 | 0 | 12 / 12 ms | 16 (1) / 16 (1) ms |
| Ctrl+↓ | 0 | 0 | 7 / 6 ms | 16 (7) / – |
| insert row (+undo) while scrolling | 0 | 0 | 8 / 16 ms | – |
| sort Z→A 200k rows while scrolling | 1 (**2780 ms**) | **0** | 2782 / 6 ms | – |
| undo sort | 2 (996 ms) | **0** | 997 / 6 ms | – |
| fill down 200k (Ctrl+Space, Ctrl+D) | 1 (1223 ms) | **0** | 1228 / 6 ms | – |
| undo fill | 1 (905 ms) | **0** | 907 / 6 ms | – |

With the flag on no phase produced a long task, including the AutoRecover snapshots of the 20 MB
document. Those had cost 142–164 ms on the UI thread while they were cloned over IPC; they now
go worker → io-host. Ctrl+S also goes through the worker's port (`route: worker-port`).

**Review fixes (Sol review, all 12 findings + gaps).**
- Save snapshots are revision-consistent for the flag-off path too: `Workbook.onBeforeMutation`
  (transact/undo/redo; engine rebuild/recalculate/async slices) lets a pending save freeze its
  not-yet-encoded blocks before the first mutation (`mirror.ts`).
- Pending host commands count as changes (`DocClient.pendingMutations`/`barrier()`): close and
  replace checks wait for them, and Undo queues behind them.
- Saves carry their document epoch; `hostFor` accepts only the current replica (`isStaleReplica`);
  the partial replica is never exported.
- Echoes are retired by each command's reply.
- Claude tools get shared-memory cancel flags plus a deadline check right before they run; duplicate
  request ids are deduped.
- Watchdog and fatal-transport handling: the replica freezes, the journal is flushed, and
  `recovery:host-failed` offers recovery.
- Chart layout and recommendations come from host queries; `hydrate()` reports `complete`.
- Print preview hydration is keyed by the document revision.
- Replica string compaction.
- Keyed annotation deltas.
- A direct-record allowlist (no preflight on the replica).
- Navigation-aware async replies.
- Exact AutoFit in the worker (OffscreenCanvas).
- Runtime request validation (`host/validate.ts`).
- The quit gate (`lifecycle/quitGate.ts`) is honoured at admission and at send time.

**Real-worker regression tests:** `host/realWorker.test.ts` (harness `host/testing/realHost.ts`)
bundles `documentHost.worker.ts` and runs it on worker_threads with the production transport and a
partial-replica client. It has one or more tests per Critical/High repro; it runs in CI with
plain vitest.

**Remaining before the flag can default to on.**
- Async UIs (selection statistics, Insert Function preview, filter menu) show a pending state
  for a frame or two while the host answers.
- Chart dialog previews (not the inserted chart) draw from a 1024-row sample.
- Settings toggle and env flag only apply to new windows.

### Wave B engine design (owner: Engine agent)
Status 2026-11-11: steps 1+3 DONE (id-keyed graph, engine-owned formula text, incremental band
edits, segment range index); step 2 partly (sort = one block pass); step 4 kernels DONE, groups landed
behind a switch; step 5 hint DONE; cut/paste incremental DONE.
- **Formula text is engine-owned** (`wb.setFormulaProvider`, installed by the FormulaEngine
  constructor). Provider revision = **token** = Σ (rows.revision + cols.revision) over every sheet
  ever seen: monotonic, and every band edit (forward, undo, redo, rollback) bumps it by exactly
  one. A cell's stamp = the token its text was valid at. `FormulaProvider.text(sheet, key, raw,
  stamp)` gets the raw text and stamp (model/sheet.ts passes them).
  - `engine/structure.ts`: `StepLog` = applied band steps by token (`BandStep`: change, dir ±1,
    effective insert/remove, ids, records). `translate(text, host, pk, from, to)` carries any text
    across steps with adjustFormulaText (one tokenization for multi-step runs:
    `adjust.ts:adjustFormulaSteps`). Inverse steps use per-change **records**
    (`host:pk -> [before, after]`) of the formulas a step rewrote, so undo restores them exactly.
  - `formulaText`: if the node knows the raw text (raw === srcText && stamp === srcTok, or
    `trust`) it renders from the node (shaped: ids + anchor text, no parse; general: translate);
    otherwise the raw text is foreign (written by a text-path op) and is translated from its stamp.
    Reads that happen before the engine has logged an order change ("behind", knownTok) are
    recorded in `unsure` and fixed by `fixUnsure` once the step is logged.
- **Band steps** (`applyStep`, called by `adjustCellFormulas` right after the order change, or by
  `takeSteps` in onChange for undo/redo/rollback/bands made without commands; commands pass the
  recorded change object, which carries `ids` / `dropped`):
  1. formulas on lines that left are **parked** (`parkedBy` change -> nodes; their spills on the
     sheet are released) and **unparked** by the opposite step (text re-rendered, `trust`);
  2. scan bounds / column-row maxima (`SheetState`, kept on line ids) follow; restored lines are
     learnt;
  3. RangeGroups (depindex.ts: endpoints on ids, fixed numbers for whole rows/columns) re-derive
     their rectangles (`refresh`, O(groups) — TODO: interval structure ordered through pos);
  4. formulas whose references the step destroys (cellDeps of removed lines, groups with an
     endpoint on them — `withEndpoint`, positional/unparsed formulas) are rewritten like
     adjustFormulaText (cell text + node re-anchored, record kept); text written into the cell
     since the node was anchored (cut/paste in the same transaction) wins, with its real stamp;
  5. spill / blocked / circular-spill extents shift; anchors the band cuts recalculate; shared
     `anchorObj` (spillParent) positions are updated in place;
  6. recalculated afterwards (`finishSteps`): groups that grew (contain every inserted line) or
     shrank (span the seam), whole rows/columns, positional, #REF!, table and (when names changed)
     name users, rewritten / unparked formulas, edits in the same change set (pre/post keys).
  Fallback: full rebuild (counted in `bandFallbacks`) for several bands in one change set, band +
  other structural change, CSE arrays on the sheet, circular state, manual / iterative calc.
  moveRange, rename and delete-sheet stay on the text path (commands rewrite, engine rebuilds).
- **Id-keyed graph**: nodes, cellDeps and spillOwner keyed by `physKey(rowId, colId)`;
  `FNode.row/col/key` derived through pos. Shaped nodes keep `ids` (4 per shape reference) and the
  shared template; their AST is re-derived from ids when the token moved (`freshAst`).
- **Sort**: a BlockKeySet change (Workbook.permuteRows, > 4096 cells) is handled by `blockChanged`:
  one pass over the block (old nodes compared with the new text, new formula cells created, spill
  owners and blocked anchors re-checked, one rect recalculated). Remaining cost: moved formulas are
  re-created per cell (their text changed). With formula groups a row-relative group survives a
  sort unchanged (only its values recalculate) — that is the way to ≤ 300 ms.
- **Kernels** (`engine/kernel.ts`): a shape template compiles once into closures (literals,
  own-sheet cell refs, arithmetic/comparison/&, unary -, %, SUM over refs with Kahan summation);
  anything else returns FALLBACK and the interpreter runs. Kernel nodes do not keep an AST.
- Reads: `cells.fastValue` (typed slots, no allocation) and `cells.peekRaw` (no text refresh) in
  readCell / write.
- **Formula groups** (`engine/groups.ts`, engine "Formula groups" section) — LANDED, OFF BY DEFAULT
  (`engineFlags.groups`; env `CELLAR_GROUPS=1`, `CELLAR_GROUP_MIN=n` for test runs; runs of
  `groupMin` = 64 rows). A vertical run of one kernel template with identical relative references
  (rows: offset or fixed id; columns: ids) is one `FGroup` vertex: members are not FNodes, their text
  is rendered from the template (provider), they evaluate in row order over a dirty member interval
  (`mark` / `pushRect` maps changed rows to members through each reference; a chain reading its own
  column above itself runs to the end). Formed at rebuild (`formGroups`) or from importer hints.
  Irregular operations split a group: an edited member leaves it; a band edit materializes the
  members it makes irregular as FNodes *as they were before the step* (`groupsBeforeStep` /
  `nodeBefore`, so parking, #REF! rewrites and undo records work unchanged) and re-runs the rest; a
  sort removes members inside the block; formulaCellsReferencing (cut/paste) dissolves groups reading
  the range; a cycle through a group dissolves it. Verified: groups.test.ts (reference scenarios
  with groups on), fast diff tier + engine tests with CELLAR_GROUPS=1 CELLAR_GROUP_MIN=3.
  200k chain edit 340 → 55 ms with groups on. TODO before default-on: long tier with groups on,
  re-merge fragmented groups when idle, group-aware sort (keep row-relative groups through a
  permutation), memory measurement at 200k.
- **Formula groups, status 2026-11-11 (late)** — still OFF by default (`engineFlags.groups`; flip the
  default in code when the long tier with groups on is clean: Vite compiles the env read away).
  - Planned BEFORE node creation (`planGroups`, sliced for cooperative builds): runs of `groupMin`
    (64) cells in a column with one text signature (template id + references relative to the row;
    canonical reference text required). Any own-sheet template groups (IF, VLOOKUP, ...): kernels
    when available, else the interpreter per member; a member whose result would spill dissolves
    its group (`GROUP_SPILLS`). Importer hints (`addFormulaGroupHint`) become groups the same way.
  - Cross-sheet references (`scanShape(text, true)`, groups only): fully absolute, deps on the
    target sheet; `dissolveForStep` handles target-sheet steps that destroy an endpoint, undo of
    recorded rewrites, and (adjustCellFormulas) rename / delete of the target sheet.
  - Evaluation: `evalGroupVector` (numeric vector kernel over `CellMap.readColumn` buffers, running
    totals as a sequential scan with early stop) in topological order; `memberValue` (scalar kernel
    / interpreter) otherwise. Big SUMs in ordered computes use `bulkSum`. Dirty groups are tracked in
    `dirtyGroups` and join every recalculation round.
  - Text: `memberRenderer` (cached per token; row-number substitution only) for the provider,
    textMany and sorts. Sort: `sortTranslator` (WorkbookEngine hook used by commands.sortRange)
    renders moved members; `blockChanged` keeps rows whose text equals the member text.
  - Numbers at 200k (groups on): perf chain 8–14 ms, full recalc 35–55 ms, memory model+engine
    113 MB, insert/delete row + undo 4–95 ms, sort 1.0–1.7 s (model permuteRows ≈ 0.8 s: rebuilds
    every moved formula Cell — Storage item, held by the lead); mixed 138 MB, chain 15 ms, band
    edits 13–181 ms, editing the lookup table 1.2 s (interpreter for 400k VLOOKUP/SUMIF members).
- **addFormulaGroupHint(sheetId, anchor, range, anchorFormula)** (importer, xlsx shared formulas):
  one column from the anchor down, every cell a formula (placeholder text allowed); becomes one
  group at the next rebuild (no per-cell parse). A text epoch in the token makes the placeholder
  texts re-render. Ignored while groups are off.
- **Cycle detection** stays Tarjan over the reachable (affected) subgraph only; with groups the
  vertex count of a recalculation is small. No global topological order is maintained.
- **Long-tier triage, 2026-11-12 (Safety net).** These are the first long-tier runs since the (g)/(h) hardening, with groups off.
  - **Results.** 166 → 108 mismatches out of 10 000, about 330 incomplete.
  - **Live fixes,** each with a test that fails without it:
    - `writeArray` queues a late round for readers of member cells it newly covers, as `writeSpill` does. Before, a FULL REBUILD (file open, band-edit fallback) could leave e.g. `=ISBLANK(A9)` over a member at its pre-write value (`csearrays.test.ts`).
    - 3D-reference formulas (`threeDNodes`) are seeded on every band step. The step only recalculated range groups meeting the seam, so a 3D point reference below or to the right of the edit kept its old value (`threeDBand.test.ts`).
    - `mergeCells` refuses to clear part of a CSE array (`cseEdits.test.ts`).
  - **Memory leak (fixed).** `CellMap.takeCols` kept a `WeakRef` per detached column. A WeakRef pins its target until the current macrotask ends, which a test file or a bench (one microtask chain) never reaches, so every workbook that deleted a column stayed alive. A single long-tier process grew to 14 GB at about 7 GB/min.
    - Fix: `compactStrings` moves the live chunks to a NEW string table and leaves the old one to the detached columns; `restore` re-interns them.
    - 500 seeds: ArrayBuffers 5.85 GB → < 40 MB; peak working set per 250-seed chunk 2.4–3.5 GB → 0.8 GB (`workbookRelease.test.ts`).
  - Remaining triage and the groups-on results are in the Safety-net report.
- **Formula groups, status 2026-11-12** — READY to default on, not flipped (lead gates it on the long
  tier with groups on). Switches: `GROUPS_DEFAULT` (engine.ts, the one-line flip), env
  `CELLAR_GROUPS=0|1` (tests, benches; `0` now forces off once the default is on),
  `setFormulaGroups(on)` (exported from `src/core/engine`, for an app setting: applies to every
  engine without an override at its next rebuild; existing groups keep working until then) and
  `EngineOptions.groups` (one engine). Tests: groups.test.ts "kill switch"; test files that force
  groups on restore the previous switch value.
  - Fixed since: members reading a CSE array are dirtied when it recalculates (writeArray pushRect,
    seed 683); groupsBeforeStep builds the post-step runs per bad interval instead of per member
    (200k mixed delete top row, groups on: cold 70 → 44 ms, warm 18 ms).
  - Fixed 2026-11-12, the 17 long-tier seeds that failed only with groups on (min 2). Each fix
    has a groups.test.ts regression test that fails without it.
    - A cut asks `formulaCellsReferencing` mid-transaction, after the move has written the cells.
      `splitGroup(make)` now makes a node only for a cell that still holds the member text; other
      cells go through `cellChanged`. Before, a node made from moved-in text looked unchanged
      there and was never calculated (104678 and 4 more).
    - Spill writes the group must see. A blocked anchor's #SPILL!, the cells `clearSpill`
      releases and the released tail of a shrinking spill now `pushRect`. Group members are
      dirtied only through value writes (100634 and 4 more).
    - Pull semantics for members. A clean member of a group reached this round, but not yet
      evaluated in topological order, is computed on demand when read (`pullMember`; a chain
      from its top). Before, an OFFSET / INDIRECT ordered before the group read a stale member
      (109851, 109165).
    - A rebuild marks the old graph's groups removed and clears `dirtyGroups`. Before, a queued
      old group started the next round and recalculated old FNodes, e.g. the band-edit
      fallback rebuild (102152; the CSE trio 101683 / 102273 / 105222; 102298).
  - Bench quick (40k, groups on, 2026-11-12, every row validated): perf full recalc 6.4 ms, chain
    edit 1.7 ms, insert / delete row + undo / redo 1.0–3.1 ms, sort 116 ms; mixed full recalc
    15 ms, chain edit 3.0 ms, lookup-table edit 25 ms, insert / delete row + undo / redo 1.0–7.5 ms,
    insert column undo 39 ms, sort 416 ms (target 300), cut/paste 1000×20 293 ms, fill down 165 ms.
    Unchanged resave 9 ms. (`bench/results/2026-11-12T02-56-56-182Z-40000-live-groups64.md`.)
  - Triage F (4,098-row running total + an OFFSET at its top: 2.3 s per edit, measured before the
    sum cache / physical map work) no longer reproduces: 105 ms per chain edit with groups off,
    20 ms with groups on, v1 ~170 ms. Guarded by engine.perf.test.ts "triage F" (< 500 ms per edit).

Next steps (in order):
1. Long tier with `CELLAR_GROUPS=1 CELLAR_GROUP_MIN=3` (lead); then flip `GROUPS_DEFAULT`.
2. Kernels for VLOOKUP / MATCH / SUMIF(S) / COUNTIF(S) / IF over vector buffers (criteria built per
   member with number-to-text).
3. Cooperative builds: the final calculation is sliced (recalcSteps; group member chunks) — 200k
   max slice perf ~23 ms, mixed ~79 ms, p99 22 ms; the rest is GC and the last graph step
   (linking planned groups, rebuildStarts). Target 8 ms p99.
4. Re-merge fragmented groups when idle; storage-side permuteRows that keeps formula objects.

Candidates (not scheduled):
- **Running totals when the sum cache gives up** (matters with groups off). `bulkSum` keeps an exact
  per-node `SumCache` only when every number in the range is a short dyadic fraction and there is
  no error. Otherwise (0.19, 0.1, an error in the summed column) every member of a running total
  `SUM($A$1:An)` rescans its whole prefix (`readColumn` + scan): O(n²) per edit feeding the chain.
  It is ~100 ms at 4,096 rows (diff seed 590, perf test "diff seeds 590 / 697"), far more at 200k.
  Fix: a shared prefix cache of Kahan states (s, comp) per (sheet, column ids, first row id),
  valid up to a row and truncated at the first changed row. A member continues from the previous
  row's state (bit-identical to the row-major scan) and records the first error position. With
  groups on, `evalGroupVector` already runs running totals as one sequential scan.
- **Dynamic + spill cycle detection** (closes the known limitation under rule 9). Record, per
  evaluation, the cells an OFFSET / INDIRECT actually read (the reads list already kept for rule 5)
  and treat them, plus every anchor → spill-cell edge of the actual spills, as edges of a runtime
  graph over the formulas evaluated in the round. Run Tarjan on that small graph when a round ends
  with a dynamic reader that read a spill cell (or a spill that covers a dynamic reader's read
  set). A non-trivial component is circular (0, flagged), like the static ones. Cost only when both
  features meet; removes `live-cycle-through-dynamic-ref-and-spill` from KNOWN_LIVE_LIMITATIONS.
- **translateFormula fast path** (fill, copy / paste, autofill of formulas). Today every target cell
  re-tokenizes the source text and re-renders it. A shaped source (template + relative operands)
  can translate by adding the row / column offset to the operands and rendering through the
  template, as `memberRenderer` does for groups (row-number substitution only), falling back to
  the tokenizer for anything unshaped (3D, names, structured refs, whole rows / columns). Expected
  to cut fill down / paste of 40k formulas (bench quick: 113–293 ms) to the model's own cost, and
  lets a filled run form its group directly instead of being re-parsed at the next rebuild.
