import { describe, expect, it } from 'vitest'
import { fitRibbon, type GroupWidths } from './ribbonFit'

const group = (id: string, overrides: Partial<GroupWidths> = {}): GroupWidths => ({
  id, full: 200, compact: 140, icons: 100, collapsed: 70, canCompact: true, priority: 0, ...overrides
})
describe('adaptive ribbon reductions', () => {
  it('keeps every group full when natural widths fit, including the exact boundary', () => {
    expect(fitRibbon([group('a'), group('b')], 400)).toEqual(['full', 'full'])
  })
  it('compacts right-to-left before hiding labels', () => {
    expect(fitRibbon([group('a'), group('b')], 350)).toEqual(['full', 'compact'])
    expect(fitRibbon([group('a'), group('b')], 250)).toEqual(['compact', 'icons'])
  })
  it('collapses secondary groups before primary editing groups', () => {
    const groups = [group('primary', { priority: -1 }), group('secondary')]
    expect(fitRibbon(groups, 175)).toEqual(['icons', 'collapsed'])
  })
  it('skips unsupported compaction and reductions that make groups wider', () => {
    const groups = [group('a', { canCompact: false, compact: 300, icons: 210 }), group('b')]
    expect(fitRibbon(groups, 300)).toEqual(['full', 'icons'])
    expect(fitRibbon(groups, 250)).toEqual(['collapsed', 'collapsed'])
  })
  it('recomputes from full on growth or tab changes without mutating input', () => {
    const groups = [group('a'), group('b')]
    expect(fitRibbon(groups, 140)).toEqual(['collapsed', 'collapsed'])
    expect(fitRibbon(groups, 400)).toEqual(['full', 'full'])
    expect(fitRibbon([group('other')], 400)).toEqual(['full'])
    expect(groups[0].full).toBe(200)
  })
  it('handles fractional widths and empty or impossibly narrow layouts deterministically', () => {
    expect(fitRibbon([group('a', { full: 200.5 })], 200)).toEqual(['compact'])
    expect(fitRibbon([], 900)).toEqual([])
    expect(fitRibbon([group('a')], 0)).toEqual(['collapsed'])
  })
  it('fits a seven-group ribbon at all supported widths', () => {
    const groups = Array.from({ length: 7 }, (_, i) => group(String(i)))
    for (const available of [886, 1086, 1266, 1386, 1906]) {
      const modes = fitRibbon(groups, available)
      expect(groups.reduce((sum, g, i) => sum + g[modes[i]], 0)).toBeLessThanOrEqual(available)
    }
  })
})
