/** Font names as the font boxes offer them: the theme's two fonts first, then ordinary ones. */
import { fontNameOf, type WorkbookTheme } from '@core/model/theme'
import type { DeepReadonly } from '@core/model/styles'
import type { FontStyle } from '@core/model/types'

export const FONTS = ['Calibri', 'Aptos', 'Arial', 'Arial Black', 'Cambria', 'Candara', 'Comic Sans MS', 'Consolas', 'Courier New', 'Georgia', 'Helvetica', 'Segoe UI', 'Tahoma', 'Times New Roman', 'Trebuchet MS', 'Verdana']
export const FONT_SIZES = ['8', '9', '10', '11', '12', '14', '16', '18', '20', '22', '24', '26', '28', '36', '48', '72']

const THEMED = / \((Headings|Body)\)$/
export const fontOptions = (theme: WorkbookTheme): string[] => [`${theme.major} (Headings)`, `${theme.minor} (Body)`, ...FONTS]
/** The font family behind an entry of the list. */
export const familyOf = (option: string): string => option.replace(THEMED, '')
/** What choosing (or typing) an entry changes: a theme font stays tied to the theme. */
export function fontPatch(option: string): Pick<FontStyle, 'name' | 'scheme'> {
  const kind = THEMED.exec(option)?.[1]
  return kind ? { scheme: kind === 'Body' ? 'minor' : 'major' } : { name: option.trim() }
}
/** The name to show for a font of the model. */
export const fontLabel = (f: DeepReadonly<FontStyle> | undefined, theme: WorkbookTheme, fallback: string): string => fontNameOf(f, theme) ?? fallback
