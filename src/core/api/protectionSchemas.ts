/** Schema of Claude's protection tool (spread into the registry in schemas.ts). */
import { z } from 'zod'
import { PERMISSIONS, type Permission } from '../model/protection'

/** snake_case names for the tool: allowInsertRows -> insert_rows. */
export const permissionName = (p: Permission) => p.slice(5).replace(/[A-Z]/g, (c, i: number) => (i ? '_' : '') + c.toLowerCase())
const NAMES = PERMISSIONS.map(([p]) => permissionName(p)).filter((n) => !n.startsWith('select_')) as [string, ...string[]]

export const protectionRegistry = {
  protection: {
    description: 'Protection of a sheet, or of the workbook structure (adding, deleting, renaming, moving, hiding sheets). Actions: status; protect_sheet (allow = what may be done besides selecting cells and editing unlocked ones); unprotect_sheet; protect_workbook; unprotect_workbook; add_edit_range (name + range: cells that stay editable on the protected sheet; set up before protecting); remove_edit_range (name). It prevents accidental edits and is not encryption. Passwords cannot be set, given or removed here: protection that has one can only be taken off by the user. If a change is refused because of protection, say so and ask before unprotecting.',
    schema: z.object({
      sheet: z.string().optional().describe('Sheet name or id; defaults to active sheet.'),
      action: z.enum(['status', 'protect_sheet', 'unprotect_sheet', 'protect_workbook', 'unprotect_workbook', 'add_edit_range', 'remove_edit_range']),
      allow: z.array(z.enum(NAMES)).optional(), name: z.string().max(255).optional(), range: z.string().optional()
    })
  }
}
