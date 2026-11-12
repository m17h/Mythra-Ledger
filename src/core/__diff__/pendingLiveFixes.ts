/**
 * PENDING LIVE FIXES: fast-tier seeds that fail on LIVE bugs another agent is fixing right now.
 * They are NOT excused. The fast tier skips exactly these seeds so the rest of the suite stays usable,
 * and reports on every run which of them still fail and which now pass. The lead removes entries (and
 * finally this list) once the fixes land. Never add a seed here without the lead's OK, and never add a
 * v1 bug here: those go in knownReferenceBugs.ts.
 *
 * Added 2026-11-11 (Safety-net), fast tier 1200 x 40, groups off.
 * 2026-11-11: family "cseArrayRange" (23 seeds) removed: Storage moves CSE array ranges with band
 *   edits and refuses partial edits; the v1 differences are v1-arrayRange-not-moved-by-band-edits,
 *   v1-allows-sorting-over-cse-array and v1-allows-changing-part-of-cse-array. All 23 seeds pass
 *   (448 ends incomplete: 7 array-moving band edits + 1 line-style resync exhaust the budget of 8).
 *   The list is empty.
 */
export const PENDING_FAMILIES = {} as const satisfies Record<string, string>

export type PendingFamily = keyof typeof PENDING_FAMILIES | string

export const PENDING_LIVE_FIXES: ReadonlyMap<number, PendingFamily> = new Map<number, PendingFamily>()
