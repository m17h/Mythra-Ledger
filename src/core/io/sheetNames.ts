/**
 * Names of sheets as files have them. Excel lets nobody type the name "History" but opens files that have it;
 * ExcelJS refuses it, so such a file could not be opened, nor a workbook with such a sheet be recovered. Names
 * that Excel does not open either are refused here too, with the reason. Imported for its effect on the library.
 */
import ExcelJS from 'exceljs/dist/exceljs.min.js'

interface LibrarySheet { id: number; _name?: string; _workbook: { _worksheets: (LibrarySheet | undefined)[] } }

Object.defineProperty(Object.getPrototypeOf(new ExcelJS.Workbook().addWorksheet('Sheet1')), 'name', {
  configurable: true,
  get(this: LibrarySheet) { return this._name },
  set(this: LibrarySheet, value: string | undefined) {
    const name = value === undefined ? `sheet${this.id}` : String(value)
    const no = (why: string): never => { throw new Error(`This file has a sheet with a name that Excel cannot open either: ${why}. Rename it in the program that made the file.`) }
    if (!name) no('it is empty')
    if (name.length > 31) no(`"${name}" has more than 31 characters`)
    if (/[\\/?*[\]:]/.test(name)) no(`"${name}" has one of the characters \\ / ? * [ ] :`)
    if (/^'|'$/.test(name)) no(`"${name}" begins or ends with an apostrophe`)
    if (this._workbook._worksheets.some((s) => s && s !== this && s._name?.toLowerCase() === name.toLowerCase())) no(`two sheets are named "${name}"`)
    this._name = name
  }
})
