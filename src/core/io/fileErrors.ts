/**
 * Error values a cell in an xlsx file can hold. Excel reports a file with another one (#SPILL!,
 * #CALC! …) as damaged; it keeps those apart from the cell, as rich values.
 */
const IN_FILES = new Set(['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A', '#GETTING_DATA'])

/**
 * The value to write for an error. Null for the result of a formula files cannot hold: without a
 * stored result, Excel and our own importer calculate the formula when the file opens.
 */
export const fileError = (code: string, formula: boolean): string | null => (IN_FILES.has(code) ? code : formula ? null : '#VALUE!')
