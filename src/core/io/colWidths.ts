/**
 * Column widths in files count digits of the workbook's default font, cell padding included: a width
 * of 9.140625 is 64 pixels when a digit takes 7 (Calibri 11, Aptos Narrow 11). The number Excel shows
 * in its Column Width box (8.43) leaves the padding out and never stands in a file.
 */

/** Width of a digit, in ems. Other fonts are taken to be like Calibri. */
const DIGIT: Record<string, number> = {
  arial: 0.556, helvetica: 0.556, 'times new roman': 0.5, verdana: 0.636, tahoma: 0.546, 'segoe ui': 0.539, cambria: 0.554, consolas: 0.55, 'courier new': 0.6, georgia: 0.614, 'trebuchet ms': 0.524
}
export function digitPixels(font?: { name: string; size: number }): number {
  if (!font || !(font.size > 0)) return 7
  return Math.max(1, Math.round(((DIGIT[font.name.toLowerCase()] ?? 0.507) * font.size * 96) / 72))
}

export const charsToPixels = (width: number, digit = 7): number => Math.round(width * digit)
export const pixelsToChars = (pixels: number, digit = 7): number => Math.trunc((Math.max(0, pixels) / digit) * 256) / 256
/** Width of the columns of a sheet that does not say. */
export const standardPixels = (digit = 7): number => Math.ceil((8 * digit + 5) / 8) * 8

/** Height of a line, in ems. */
const LINE: Record<string, number> = {
  arial: 1.15, helvetica: 1.15, 'times new roman': 1.15, verdana: 1.215, tahoma: 1.207, 'segoe ui': 1.33, cambria: 1.172, consolas: 1.17, 'courier new': 1.133, georgia: 1.136, 'trebuchet ms': 1.16
}
/** Height of a row without contents: that of the default font. */
export const standardRowPixels = (font: { name: string; size: number }): number => Math.round(((LINE[font.name.toLowerCase()] ?? 1.2207) * font.size * 96) / 72 + 1.95)

/** A column as wide as before, counted in digits of the new default font. */
export const refitPixels = (pixels: number, was: number, now: number): number =>
  Math.round(pixels <= was + PADDING ? (pixels * (now + PADDING)) / (was + PADDING) : ((pixels - PADDING) / was) * now + PADDING)
const PADDING = 5

/** Files of this app up to 0.2.0 counted the padding twice; their metadata sheet has no `widths`. */
export const oldCharsToPixels = (width: number): number => Math.trunc(width * 7 + 5)
