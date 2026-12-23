/** Colour sets and font pairs the user made under Page Layout > Themes; kept for all workbooks. */
import { create } from 'zustand'
import { THEME_SLOTS } from '@core/model/theme'
import type { ColorSet, FontPair } from '@core/model/themes'

const KEY = 'cellar.customThemes'
interface CustomThemes { colors: ColorSet[]; fonts: FontPair[] }

function load(): CustomThemes {
  try {
    const v = JSON.parse(localStorage.getItem(KEY) ?? '{}') as Partial<CustomThemes>
    return {
      colors: (Array.isArray(v.colors) ? v.colors : []).filter((c) => typeof c?.name === 'string' && THEME_SLOTS.every((s) => /^#[0-9a-f]{6}$/i.test(c.colors?.[s] ?? ''))),
      fonts: (Array.isArray(v.fonts) ? v.fonts : []).filter((f) => [f?.name, f?.major, f?.minor].every((x) => typeof x === 'string' && x))
    }
  } catch { return { colors: [], fonts: [] } }
}
export const useCustomThemes = create<CustomThemes>(load)

/** A set with the same name is replaced. */
function add<T extends { name: string }>(list: T[], item: T): T[] {
  return [...list.filter((x) => x.name.toLowerCase() !== item.name.toLowerCase()), item].sort((a, b) => a.name.localeCompare(b.name))
}
function save(next: Partial<CustomThemes>): void {
  useCustomThemes.setState(next)
  try { localStorage.setItem(KEY, JSON.stringify(useCustomThemes.getState())) } catch { /* storage unavailable */ }
}
export const saveColorSet = (c: ColorSet): void => save({ colors: add(useCustomThemes.getState().colors, c) })
export const saveFontPair = (f: FontPair): void => save({ fonts: add(useCustomThemes.getState().fonts, f) })
