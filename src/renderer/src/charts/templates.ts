/** Chart templates (Chart Design › Save as Template): saved looks, kept with the app's settings on this computer. */
import { create } from 'zustand'
import type { ChartTemplate } from '@core/charts/presets'

const KEY = 'cellar.chartTemplates'
function load(): ChartTemplate[] {
  try {
    const v = JSON.parse(globalThis.localStorage?.getItem(KEY) ?? '[]') as unknown
    return Array.isArray(v) ? v.filter((t): t is ChartTemplate => !!t && typeof t === 'object' && typeof (t as ChartTemplate).id === 'string' && typeof (t as ChartTemplate).name === 'string' && !!(t as ChartTemplate).chart && Array.isArray((t as ChartTemplate).series)) : []
  } catch {
    return []
  }
}
export const useTemplates = create<{ list: ChartTemplate[] }>(() => ({ list: load() }))
function store(list: ChartTemplate[]): void {
  useTemplates.setState({ list })
  try { globalThis.localStorage?.setItem(KEY, JSON.stringify(list)) } catch { /* storage is full or off: the templates last until the app closes */ }
}
/** Add a template; one with the same name is replaced. */
export const saveTemplate = (t: ChartTemplate): void => store([...useTemplates.getState().list.filter((x) => x.name.toLowerCase() !== t.name.toLowerCase()), t].sort((a, b) => a.name.localeCompare(b.name)))
export const deleteTemplate = (id: string): void => store(useTemplates.getState().list.filter((t) => t.id !== id))
