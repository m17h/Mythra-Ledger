/** What main says about this window and the others (shared/views.ts). */
import { create } from 'zustand'
import type { WindowsInfo } from '../../../shared/views'

export const useViews = create<WindowsInfo>(() => ({ index: 1, count: 1, pair: null, hidden: 0 }))
