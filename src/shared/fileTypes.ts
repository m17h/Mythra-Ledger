/** File types the app opens and saves, by extension (shared by main and the renderer). */

export const WORKBOOK = /\.(xlsx|xlsm)$/i
/** Opened as a new workbook based on them; never saved to. */
export const TEMPLATE = /\.(xltx|xltm|xlt|ots)$/i
/** Formats that are read but not written: older Excel, binary Excel and OpenDocument, with their templates. */
export const FOREIGN = /\.(xls|xlt|xlsb|ods|ots)$/i
export const TEXT_TABLE = /\.(csv|tsv)$/i
export const OPENABLE = ['xlsx', 'xlsm', 'xltx', 'xltm', 'xls', 'xlt', 'xlsb', 'ods', 'ots', 'csv', 'tsv']

export const isOpenable = (path: string): boolean => WORKBOOK.test(path) || TEMPLATE.test(path) || FOREIGN.test(path) || TEXT_TABLE.test(path)
/** The type to write for a workbook path. */
export const workbookFormat = (path: string): 'xlsx' | 'xlsm' => (/\.xlsm$/i.test(path) ? 'xlsm' : 'xlsx')
export const stripExtension = (name: string): string => name.replace(/\.(xlsx|xlsm|xltx|xltm|xls|xlt|xlsb|ods|ots|csv|tsv)$/i, '')
/** Text a query can read. */
export const TEXT_SOURCE = /\.(csv|tsv|txt|prn|json|xml|html?)$/i
/** SQLite databases. */
export const DATABASE = /\.(db|db3|sqlite|sqlite3)$/i
