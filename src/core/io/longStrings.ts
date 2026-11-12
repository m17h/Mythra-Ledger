export interface LongStringCell { address: string; length: number }
export interface SheetLongStrings { sheet: string; count: number; cells: LongStringCell[] }
export function longStringNotice(sheets: SheetLongStrings[]): string | undefined {
  const count = sheets.reduce((n, sheet) => n + sheet.count, 0)
  if (!count) return undefined
  const cells = sheets.flatMap(s => s.cells.map(c => `'${s.sheet.replace(/'/g, "''")}'!${c.address} (${c.length.toLocaleString()} characters)`)).slice(0, 20)
  return `Saved without truncating ${count.toLocaleString()} cell${count === 1 ? '' : 's'} over Excel's 32,767-character limit: ${cells.join(', ')}${count > cells.length ? `, and ${count - cells.length} more` : ''}. Excel may not preserve these long values.`
}
