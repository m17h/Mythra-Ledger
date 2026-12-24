/** What main says about this window and the others (shared/views.ts). */
import { create } from 'zustand'
import type { Pointing, WindowsInfo } from '../../../shared/views'

export const useViews = create<WindowsInfo & { /** A formula written in another window takes cells of this one. */ pointing: Pointing | null }>(() => ({ index: 1, count: 1, pair: null, hidden: 0, pointing: null }))
