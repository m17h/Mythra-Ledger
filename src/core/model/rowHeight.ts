/**
 * Whether a row's height was chosen by a person or follows from its contents (Excel's customHeight)
 * is part of the height itself: an automatic height is a multiple of 1/1024 px plus 1/65536 px. So
 * it is there wherever heights go (undo, replica, AutoRecover, inserted and copied rows, versions)
 * and drawing never notices. Heights people or files choose are kept to the last digit; none of
 * them looks like this by itself. A row without a height is automatic too: it has the default one.
 */
const MARK = 65536
const GRAIN = 64

/** Height (px at zoom 1) of a line of text in a font of `px`: Excel's for Calibri, to a pixel. Rows allow for it and texts are drawn with it. */
export const textLine = (px: number): number => Math.round(px * 1.25 + 1.4)
/** The same for text drawn at a zoom, `px` as drawn. */
export const lineAt = (px: number, zoom: number): number => textLine(px / zoom) * zoom

/** The stored form of an automatic height of `px`. */
export const autoHeight = (px: number): number => (Math.round(px * (MARK / GRAIN)) * GRAIN + 1) / MARK
export const isAutoHeight = (h: number | undefined): boolean => h === undefined || (h * MARK) % GRAIN === 1
/** The height without the mark. */
export const plainHeight = (h: number): number => (isAutoHeight(h) ? h - 1 / MARK : h)
/** `ht` of a file (points). */
export const heightInPoints = (h: number): number => (isAutoHeight(h) ? Math.round(plainHeight(h) * 750) / 1000 : h * 3 / 4)
/** `ht` and `customHeight` of a file as a stored height. */
export const heightFromFile = (points: number, custom: boolean): number => (custom ? points * 4 / 3 : autoHeight(points * 4 / 3))
/** The attributes of <row>. */
export const rowHeightXml = (h: number): string => ` ht="${heightInPoints(h)}"${isAutoHeight(h) ? '' : ' customHeight="1"'}`
