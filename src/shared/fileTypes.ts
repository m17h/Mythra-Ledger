/** File types the app opens and saves, by extension (shared by main and the renderer). */

export const WORKBOOK = /\.(xlsx|xlsm)$/i
/** Opened as a new workbook based on them; never saved to. */
export const TEMPLATE = /\.(xltx|xltm)$/i
export const TEXT_TABLE = /\.(csv|tsv)$/i
export const OPENABLE = ['xlsx', 'xlsm', 'xltx', 'xltm', 'csv', 'tsv']

export const isOpenable = (path: string): boolean => WORKBOOK.test(path) || TEMPLATE.test(path) || TEXT_TABLE.test(path)
/** The type to write for a workbook path. */
export const workbookFormat = (path: string): 'xlsx' | 'xlsm' => (/\.xlsm$/i.test(path) ? 'xlsm' : 'xlsx')
export const stripExtension = (name: string): string => name.replace(/\.(xlsx|xlsm|xltx|xltm|csv|tsv)$/i, '')
