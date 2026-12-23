/** Only the cell styles of an xlsx file, for Merge Styles: its sheets are not read. */
import JSZip from 'jszip'
import type { NamedStyle } from '../model/types'
import { DEFAULT_THEME } from '../model/theme'
import { StyleSource } from './preserve/styles'
import { defaultFontFrom } from './styleParts'
import { themeFromXml } from './themeXml'

export async function readCellStyles(bytes: ArrayBuffer | Uint8Array): Promise<NamedStyle[]> {
  let zip: JSZip
  try { zip = await JSZip.loadAsync(bytes) } catch { throw new Error('This file is not an Excel workbook (.xlsx or .xlsm)') }
  const part = (end: string) => zip.file(new RegExp(`(^|/)${end}$`))[0]?.async('string')
  const styles = await part('styles\\.xml')
  if (!styles) throw new Error('This file is not an Excel workbook (.xlsx or .xlsm)')
  const themeXml = await part('theme/theme1\\.xml')
  const theme = themeXml ? themeFromXml(themeXml) : DEFAULT_THEME
  return new StyleSource(styles).cellStyles({ theme, font: defaultFontFrom(styles, theme) })
}
