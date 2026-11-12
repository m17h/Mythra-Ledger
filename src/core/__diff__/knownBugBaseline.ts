/**
 * Baseline shares for the KNOWN_REFERENCE_BUGS guard in differential.test.ts: the fraction of all
 * executed steps that each allowlist entry excused (plus resyncs per step and cut-short sequences per
 * sequence). The suite fails if a share grows past 2x its baseline (+ SHARE_SLACK) — a sign that a
 * real regression is hiding behind an allowlist class. Entries absent here must stay under
 * SHARE_SLACK.
 *
 * Measured on the fast tier (1200 x 40); the long tier (10 000 x 80) diverges more per sequence, so
 * where its share is higher the baseline is the long-tier figure. Update only with the lead's OK, and
 * note the date and reason here.
 *
 * 2026-11-11 (a): first measurement, live tree mid-Wave-1.
 * 2026-11-11 (b): + line-style combos in the generator (normal-does-not-override-line-style; resyncs
 *   rose because those combos diverge styles), + long-tier classes (stale-dynamic-reader,
 *   static-spill-self-circularity, spurious-circularity, incremental-differs-from-rebuild, cascade).
 *   Tree still not fully green (long tier: 12 open seeds); re-measure once it is.
 * 2026-11-11 (c): + stale-after-shrinking-delete (2 steps / 1200 seqs, share 0.00003) and
 *   stale-reader-of-moved-spill (4 steps, 0.00006), fast tier fully green; floor value 0.0002 like the
 *   other rare classes.
 * 2026-11-11 (d): full re-baseline (lead's request) from the fast tier (30/30 green) and the long tier
 *   (16 of 10 000 sequences still failing on live bugs routed to the Engine agent, which barely moves
 *   these shares). Each value = max(fast, long), rounded up; 0.0002 floor for rare classes.
 *   incremental-differs-from-rebuild removed (retired: re-derivation is downstream-only).
 *   Raw (fast / long): clipping 0.0888 / 0.0947, line-style 0.1156 / 0.0974, blank 0.0554 / 0.0741,
 *   open-ended 0.0121 / 0.0151, spill-blocked 0.0062 / 0.0092, dynamic-self-reference 0.0029 / 0.0007,
 *   static-spill-self-circularity – / 0.00017, stale-dynamic-reader – / 0.00012, cascade – / 0.00008,
 *   spurious-circularity 0.00002 / 0.0001, shrinking-delete 0.00003 / 0.00001, moved-spill 0.00006 /
 *   0.00001, resyncs 0.0064 / 0.0041, cutShort 0.0008 / 0.
 * 2026-11-11 (e): + rebuild-spill-conflict-order (post-resync only; 14 steps in 3 long-tier seqs,
 *   0.000015; floor). Re-run on the Engine agent's green checkpoint: fast 32/32, long 9 of 10 000
 *   failing (all routed live bugs / open Engine questions); every share within its (d) value.
 * 2026-11-11 (g): RE-BASELINE (lead-approved) after the harness hardening A-F (corrected results,
 *   provenance-only resyncs, incompletes by reason, CSE / 3D / table / block coverage). FAST TIER ONLY
 *   (1176 of 1200 x 40 sequences; the 24 pendingLiveFixes.ts seeds are skipped): the LONG-TIER
 *   NUMBERS ARE STILL TO BE FOLDED IN (the lead schedules that run). Rule: new = max(fast observed,
 *   old (e) value) x 1.1, rounded up; rare classes keep the 0.0002 floor. Incompletes now have one
 *   budget per reason. Old (e) -> observed fast -> new:
 *     explicit-range-clipping 0.095 -> 0.1014 -> 0.112; blank-in-sort-unique 0.075 -> 0.0095 -> 0.083;
 *     normal-does-not-override-line-style 0.116 -> 0.0092 -> 0.128; open-ended 0.0152 -> 0.0009 -> 0.0168;
 *     spill-blocked 0.0093 -> 0.00001 -> 0.0103; dynamic-self-reference 0.0029 -> 0.0060 -> 0.0067;
 *     static-spill-self-circularity 0.0002 -> 0.0260 -> 0.0287. It grew because the corrected-result
 *       rework (A/B) no longer lets explicit-range clipping excuse unverified differences. A formula
 *       whose area includes its own corrected result box is now credited to this class (and verified),
 *       where the old clipping class absorbed it without a check;
 *     stale-reader-of-moved-spill 0.0002 -> 0.00009 -> 0.0002 (floor);
 *     live-cycle-through-dynamic-ref-and-spill (new, live limitation) - -> 0.0025 -> 0.0028;
 *     cut-drops-inherited-line-style, allows-changing-part-of-cse-array, cut-whole-cse-array-drops-array
 *       (new) - -> <= 0.00004 -> 0.0002 (floor);
 *     resyncs 0.0064 -> 0.0098 -> 0.0108;
 *     incomplete 0.0008 -> 0.0204 -> 0.0225 (the stricter harness stops sequences it used to resync
 *       through: op on excused data whose effect is never excusable). Per reason: history 0.0085 -> 0.0094,
 *       style 0.0043 -> 0.0047, pivot 0.0043 -> 0.0047, value 0.0026 -> 0.0029, formula 0.0009 -> 0.0010;
 *       a reason with no budget must stay under SHARE_SLACK.
 * 2026-11-11 (h): CSE re-baseline (lead-approved) after Storage moved CSE array ranges with band edits
 *   and live refuses partial-array edits and array-moving sorts (Excel). FAST TIER ONLY, all 1200 x 40
 *   sequences (pendingLiveFixes.ts is empty), two identical runs. Same rule as (g): new = max(fast
 *   observed, previous) x 1.1, rounded up, 0.0002 floor; only the keys the CSE work added or moved:
 *     v1-arrayRange-not-moved-by-band-edits (new) - -> 0.00402 -> 0.0045;
 *     v1-allows-sorting-over-cse-array (new) - -> 0.00003 -> 0.0002 (floor);
 *     v1-allows-changing-part-of-cse-array 0.0002 -> 0.00083 -> 0.001 (now also fill / typing into
 *       any member, and the 23 former cseArrayRange seeds);
 *     resyncs 0.0108 -> 0.0134 -> 0.0148 (one resync per array-moving band edit, held back past its
 *       undo / redo);
 *     incomplete:resyncs (new reason) - -> 0.00083 -> 0.001 (seed 448: 7 array-moving band edits).
 *   Every other key is at or under its (g) value (incomplete 0.0208, history 0.0083, style 0.0042,
 *   pivot 0.0042, value 0.0025, formula 0.0008) and is unchanged.
 * 2026-11-12 (i): LONG TIER FOLDED IN (lead-approved rule): new = max(previous, long observed x 1.1),
 *   rounded up, 0.0002 floor; the previous values already cover the fast tier x 1.1. Long tier =
 *   10 000 x 80, groups off AND groups on (CELLAR_GROUPS=1 CELLAR_GROUP_MIN=2), each run as 40
 *   chunks of 250 seeds; the larger of the two per key. NOT a clean tree: 108 (off) / 110 (on) of
 *   10 000 sequences still mismatch (triage handed over; mismatched seeds still count their steps).
 *   Changed keys, long observed -> new: explicit-range-clipping 0.1247 -> 0.1372; incomplete 0.0339
 *   -> 0.0373; incomplete:history 0.0104 -> 0.0114, :pivot 0.0045 -> 0.005, :value 0.0084 -> 0.0093,
 *   :formula 0.0012 -> 0.0014, :resyncs 0.0045 -> 0.005, :outcome (new) 0.0008 -> 0.00091. New classes
 *   at the 0.0002 floor: spill-into-merged-cells, stale-3d-reader-after-band-edit,
 *   paste-values-drops-empty-text, paste-drops-cse-array, rebuild-reads-cse-member-before-array.
 *   Every other key is under its previous value and is unchanged.
 * 2026-11-12 (j): second long-tier fold, same rule (new = max(previous, long observed x 1.1), rounded up,
 *   0.0002 floor), long tier groups off and groups on at min 2, 40 x 250-seed chunks each, after the
 *   approved classes / normalization of 2026-11-12 (b). Mismatches 92 -> 50 (off) and 49 (on; 0 groups-on-only).
 *   Changed, long observed -> new: explicit-range-clipping 0.1251 -> 0.1376; incomplete:history 0.0104 -> 0.0115,
 *   :formula 0.0013 -> 0.0015, :resyncs 0.0049 -> 0.0054. New at the floor: copy-drops-inherited-line-style,
 *   line-format-drops-inherited-line-style. Every other key is under its previous value and is unchanged.
 */
export const SHARE_SLACK = 0.002

export const KNOWN_BUG_BASELINE = {
  measured: '2026-11-12 (j): max(previous, long tier groups off and groups on at min 2 x 1.1)',
  shares: {
    'v1-explicit-range-clipping': 0.1376,
    'v1-blank-in-sort-unique-is-NA': 0.083,
    'v1-normal-does-not-override-line-style': 0.128,
    'v1-open-ended-clipping-extent': 0.0168,
    'v1-spill-blocked-by-formula-cell': 0.0103,
    'v1-dynamic-self-reference': 0.0067,
    'v1-static-spill-self-circularity': 0.0287,
    'v1-cascade-from-known-bug': 0.0002,
    'v1-stale-dynamic-reader': 0.0002,
    'v1-spurious-circularity': 0.0002,
    'v1-stale-after-shrinking-delete': 0.0002,
    'v1-stale-reader-of-moved-spill': 0.0002,
    /** Added 2026-11-11 (f): reclassified seed 106648 (was reported as live). Floor. */
    'v1-missed-cycle-through-actual-spill': 0.0002,
    'v1-cut-drops-inherited-line-style': 0.0002,
    'v1-allows-changing-part-of-cse-array': 0.001,
    /** Added 2026-11-11 (h). */
    'v1-allows-sorting-over-cse-array': 0.0002,
    /** Added 2026-11-11 (h). */
    'v1-arrayRange-not-moved-by-band-edits': 0.0045,
    'v1-cut-whole-cse-array-drops-array': 0.0002,
    /** Known LIVE limitation (separate list in knownReferenceBugs.ts): values of cycle members only. */
    'live-cycle-through-dynamic-ref-and-spill': 0.0028,
    /** Resyncs per step. */
    resyncs: 0.0148,
    /** Incomplete sequences per sequence (all reasons), and one budget per reason. */
    incomplete: 0.0373,
    'incomplete:history': 0.0115,
    'incomplete:style': 0.0047,
    'incomplete:pivot': 0.005,
    'incomplete:value': 0.0093,
    'incomplete:formula': 0.0015,
    'incomplete:resyncs': 0.0054,
    /** Added 2026-11-12 (i). */
    'incomplete:outcome': 0.00091,
    'v1-spill-into-merged-cells': 0.0002,
    'v1-stale-3d-reader-after-band-edit': 0.0002,
    'v1-paste-values-drops-empty-text': 0.0002,
    'v1-paste-drops-cse-array': 0.0002,
    'v1-rebuild-reads-cse-member-before-array': 0.0002,
    /** Added 2026-11-12 (j). */
    'v1-copy-drops-inherited-line-style': 0.0002,
    'v1-line-format-drops-inherited-line-style': 0.0002
  } as Record<string, number>
}
