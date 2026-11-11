export type Reduction = 'full' | 'compact' | 'icons' | 'collapsed'
export interface GroupWidths {
  id: string
  full: number
  compact: number
  icons: number
  collapsed: number
  canCompact: boolean
  /** Larger values collapse first; ties reduce right-to-left. */
  priority: number
}

/** Always start from natural widths, so widening restores commands without hysteresis loops. */
export function fitRibbon(groups: readonly GroupWidths[], available: number): Reduction[] {
  const modes: Reduction[] = groups.map(() => 'full')
  let width = groups.reduce((sum, g) => sum + g.full, 0)
  const reduce = (i: number, mode: Reduction) => {
    const saving = groups[i][modes[i]] - groups[i][mode]
    if (saving <= 0) return
    width -= saving
    modes[i] = mode
  }
  // Compact large commands before hiding any labels; preserve the primary editing groups longest.
  const order = groups.map((_, i) => i).sort((a, b) => groups[b].priority - groups[a].priority || b - a)
  for (const mode of ['compact', 'icons', 'collapsed'] as const) {
    for (const i of order) {
      if (width <= available) return modes
      if (mode === 'compact' && !groups[i].canCompact) continue
      reduce(i, mode)
    }
  }
  return modes
}
