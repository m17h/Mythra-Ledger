/** Objects that run an action when clicked: the name of a macro in the file, that only this app has. */
const PREFIX = 'MythraAction_'

/** What an object says in `macro` to run the action with this id. */
export const actionMacro = (id: string): string => `[0]!${PREFIX}${id.replaceAll('-', '_')}`
/** Whether a macro of an object is an action of this app (and not VBA). */
export const isActionMacro = (macro: string | undefined): boolean => !!macro && macro.replace(/^\[\d+\]!/, '').startsWith(PREFIX)
/** Excel may write another number in front, or none. */
export const runsAction = (macro: string | undefined, id: string): boolean => !!macro && macro.replace(/^\[\d+\]!/, '') === actionMacro(id).slice(4)
