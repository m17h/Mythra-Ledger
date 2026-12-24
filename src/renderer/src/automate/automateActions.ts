/** Commands of the Automate tab, the shortcuts of saved actions, and the objects that run them. */
import { actionMacro, exportActions, importActions, isActionMacro, type InputValues, type SavedAction } from '@core/actions'
import { setActionKeys, shortcutOwner } from '../commands/keyboard'
import { register, run } from '../commands/registry'
import { objectsCmd } from '../host/cmd'
import { useDoc } from '../state/doc'
import { errorText } from '../state/helpers'
import { useUi } from '../state/ui'
import { actionOfMacro, findAction, freeName, keepAction, listActions, type Kept, type Place } from './library'
import { setRelative, startRecording, stopRecording, useRecorder } from './record'
import { runKept } from './run'

const notEditing = (): boolean => !useUi.getState().editing
const say = (title: string, text: string): void => void useUi.getState().showMessage(title, text)

/** Stop, and show what was recorded: it is kept when the user saves it there. */
export async function finishRecording(): Promise<void> {
  const r = await stopRecording()
  if (!r) return
  if (!r.steps.length) return say('Record Action', r.cannot.length ? `Nothing was recorded. This cannot be part of an action:\n\n${r.cannot.map((c) => `• ${c}`).join('\n')}` : 'Nothing was recorded: the workbook was not changed.')
  const place: Place = 'app'
  useUi.getState().openDialog({ type: 'actionEditor', place, draft: { name: freeName('Action 1', place), steps: r.steps, ...(r.anchor ? { anchor: r.anchor } : {}) }, cannot: r.cannot })
}

export function saveFile(action: SavedAction[]): void {
  const url = URL.createObjectURL(new Blob([exportActions(action)], { type: 'application/json' })), a = document.createElement('a')
  a.href = url
  a.download = `${(action.length === 1 ? action[0].name : 'Actions').replace(/[\\/:*?"<>|]/g, ' ').trim() || 'Action'}.mythra-action`
  a.click()
  setTimeout(() => URL.revokeObjectURL(url), 10_000)
}
/** Ask for a file and show the actions in it. One is opened in the editor; several are kept in the app once the user agrees. */
export function openFile(): void {
  const input = document.createElement('input')
  input.type = 'file'
  input.accept = '.mythra-action,.json'
  input.onchange = () => { const f = input.files?.[0]; if (f) void takeFile(f).catch((e) => say('Import Actions', errorText(e))) }
  input.click()
}
export async function takeFile(file: { size: number; name: string; text(): Promise<string> }): Promise<void> {
  if (file.size > 32_000_000) throw new Error('This file is too large.')
  const { actions, bad } = importActions(await file.text())
  if (actions.length === 1) {
    const { id: _id, ...draft } = actions[0]
    return useUi.getState().openDialog({ type: 'actionEditor', place: 'app', draft: { ...draft, name: freeName(draft.name, 'app'), shortcut: usable(draft.shortcut) } })
  }
  const note = bad.length ? `\n\n${bad.length} could not be read: ${bad.slice(0, 3).join('; ')}` : ''
  const b = await useUi.getState().showMessage('Import Actions', `Keep these ${actions.length} actions in the app? Look at what they do under Manage before you run them.\n\n${actions.map((a) => `• ${a.name}`).slice(0, 30).join('\n')}${note}`, ['Import', 'Cancel'])
  if (b !== 'Import') return
  for (const a of actions) await keepAction({ ...a, name: freeName(a.name, 'app'), shortcut: usable(a.shortcut) }, 'app')
  useUi.getState().openDialog({ type: 'actionList' })
}
/** Why an action cannot have this shortcut, or null. */
export function shortcutProblem(shortcut: string, id?: string): string | null {
  const own = shortcutOwner(shortcut)
  if (own) return `This shortcut is taken by ${own}.`
  const other = listActions().find((k) => k.action.shortcut === shortcut && k.action.id !== id)
  return other ? `This shortcut runs “${other.action.name}”.` : null
}
const usable = (shortcut: string | undefined): string | undefined => (shortcut && !shortcutProblem(shortcut) ? shortcut : undefined)

const MISSING = 'This object runs a saved action that is neither in this workbook nor in the app on this computer. Right-click it and choose Assign Action to give it another one.'
/** An object with a macro was clicked. False: it is a macro of Excel. */
export function runMacro(macro: string): boolean {
  if (!isActionMacro(macro)) return false
  const kept = actionOfMacro(macro)
  if (kept) void runKept(kept); else say('Mythra Ledger', MISSING)
  return true
}
/** The action a click on an object runs from now on. null: none. */
export function assignAction(sheetId: string, id: string, action: SavedAction | null): void {
  objectsCmd.updateObjects(useDoc.getState().workbook, sheetId, [{ id, set: { macro: action ? actionMacro(action.id) : undefined } }], { label: 'Assign Action' })
}

export function registerAutomateActions(): void {
  register([
    { id: 'automate.record', label: 'Record Action', run: () => (useRecorder.getState().on ? finishRecording() : startRecording()), enabled: notEditing },
    { id: 'automate.relative', label: 'Use Relative References', run: () => setRelative(!useRecorder.getState().relative) },
    { id: 'automate.manage', label: 'Manage Actions…', run: () => useUi.getState().openDialog({ type: 'actionList' }), enabled: notEditing },
    { id: 'automate.new', label: 'New Action…', run: () => useUi.getState().openDialog({ type: 'actionEditor', place: 'app', draft: { name: freeName('Action 1', 'app'), steps: [] } }), enabled: notEditing },
    { id: 'automate.import', label: 'Import Action…', run: openFile, enabled: notEditing },
    { id: 'automate.run', label: 'Run Action', run: (arg) => { const a = typeof arg === 'string' ? findAction(arg) : (arg as Kept | { kept: Kept; values: InputValues } | undefined); if (a) return 'kept' in a ? runKept(a.kept, a.values) : runKept(a) }, enabled: notEditing },
    { id: 'automate.assign', label: 'Assign Action…', run: (arg) => { const a = arg as { sheetId: string; id: string } | undefined; if (a) useUi.getState().openDialog({ type: 'assignAction', ...a }) }, enabled: notEditing }
  ])
  setActionKeys((shortcut) => {
    const kept = listActions().find((k) => k.action.shortcut === shortcut)
    if (kept) run('automate.run', kept)
    return !!kept
  })
}
