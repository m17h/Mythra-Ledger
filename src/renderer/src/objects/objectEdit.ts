/**
 * What can be done with the selected drawing objects, whatever their kind: copying, order, groups,
 * alignment, turning, looks; the keys and the menu for it. Each is one undo step.
 */
import { newId } from '@core/model/workbook'
import type { ImageDef } from '@core/model/types'
import { parseElement } from '@core/charts/edit'
import type { AlignAction, ObjectChange, ZOrderAction } from '@core/commands/objects'
import { placeAll, placementOf, sheetAxes, type ObjectRef, type Place, uprightOf } from '@core/shapes/place'
import { lookAt, setLook, setParas, type LookPatch } from '@core/shapes/text'
import type { Placement, ShapeDef, ShapeText, TextLook, TextPara } from '@core/shapes/types'
import { objectsCmd as objects } from '../host/cmd'
import { useDoc } from '../state/doc'
import { modKey, useUi, type MenuItem } from '../state/ui'
import { focusGrid } from '../grid/controller'
import { deleteSelectedElement, openFormat, stepElement } from '../charts/chartActions'
import { currentChart, selectElement, useCharts } from '../charts/state'
import { selectedObjects, selectIds, selectMade, useObjects } from './state'
import { inSlicer, slicerItems, slicerKey } from '../slicers/slicerActions'
import { textEditor, useTextEditing } from './TextEditor'

const doc = () => { const d = useDoc.getState(); return { wb: d.workbook, sheetId: d.activeSheetId, sheet: d.workbook.getSheet(d.activeSheetId)!, sel: d.selection } }
export const say = (text: unknown): void => void useUi.getState().showMessage('Mythra Ledger', text instanceof Error ? text.message : String(text))
/** Commands say why something cannot be done. */
export function attempt(fn: () => void): void { try { fn() } catch (e) { say(e) } }

const isShape = (r: ObjectRef): r is Extract<ObjectRef, { kind: 'shape' }> => r.kind === 'shape'
export const hasText = (r: ObjectRef): boolean => isShape(r) && (r.obj.kind === 'shape' || (r.obj.kind === 'control' && ['checkBox', 'optionButton', 'groupBox', 'label', 'button'].includes(r.obj.control?.type ?? '')))

/** The selected objects, and in place of groups all that is in them. */
export function selectedParts(): ObjectRef[] {
  const s = selectedObjects()
  if (!s) return []
  const all = objects.sheetObjects(doc().wb, s.sheetId), groups = new Set(s.refs.filter((r) => isShape(r) && r.obj.kind === 'group').map((r) => r.obj.id)), out = s.refs.filter((r) => !groups.has(r.obj.id))
  for (const r of all) {
    if (r.obj.group === undefined || !groups.has(r.obj.group)) continue
    if (isShape(r) && r.obj.kind === 'group') groups.add(r.obj.id)
    else out.push(r)
  }
  return out
}
/** Places of the selected objects on the sheet, px at zoom 1. */
export function selectedPlaces(): { id: string; place: Place }[] {
  const s = selectedObjects(), sheet = s && doc().wb.getSheet(s.sheetId)
  if (!sheet) return []
  const all = new Map(placeAll(sheet.props, sheetAxes(sheet)).map((p) => [p.ref.obj.id, p.place]))
  return s.refs.flatMap((r) => { const place = all.get(r.obj.id); return place ? [{ id: r.obj.id, place }] : [] })
}

/** Change the selected objects: `set` for each of them (null = leave it). */
export function changeParts(label: string, set: (r: ObjectRef) => ObjectChange['set'] | null, parts: ObjectRef[] = selectedParts()): void {
  const s = selectedObjects()
  if (!s) return
  const changes = parts.flatMap((r): ObjectChange[] => { const p = set(r); return p ? [{ id: r.obj.id, set: p }] : [] })
  attempt(() => objects.updateObjects(doc().wb, s.sheetId, changes, { label }))
}
export const changeShapes = (label: string, set: (s: ShapeDef) => Partial<ShapeDef> | null): void => changeParts(label, (r) => (isShape(r) && !['other', 'group', 'slicer'].includes(r.obj.kind) ? set(r.obj) : null))
/** Moving and sizing are switched off for this slicer. */
export const isFixed = (id: string): boolean => !!doc().sheet?.props.shapes?.find((s) => s.id === id)?.slicer?.fixed
export function changePlaces(label: string, to: (p: Place, id: string) => Partial<Place>, placement?: Placement): void {
  const s = selectedObjects()
  if (s) attempt(() => objects.updateObjects(doc().wb, s.sheetId, selectedPlaces().filter(({ id }) => !isFixed(id)).map(({ id, place }) => ({ id, place: to(place, id), ...(placement ? { placement } : {}) })), { label }))
}
export function setPlacement(placement: Placement): void {
  const s = selectedObjects()
  if (s) attempt(() => objects.updateObjects(doc().wb, s.sheetId, s.refs.filter((r) => r.obj.group === undefined).map((r) => ({ id: r.obj.id, placement })), { label: 'Object positioning' }))
}
export const placementNow = (): Placement | null => { const s = selectedObjects(); return s ? placementOf(s.refs[s.refs.length - 1].obj.anchor) : null }

// ---------------------------------------------------------------------------
// text
// ---------------------------------------------------------------------------

const EMPTY: ShapeText = { paras: [{ runs: [] }] }
/** The look text commands show: of what is selected in the text being edited, else of the leading shape. */
export function textLook(): TextLook | null {
  const now = useTextEditing.getState().now
  if (now) return now.look
  const part = selectedParts().filter(hasText).at(-1) as { obj: ShapeDef } | undefined
  return part ? lookAt(part.obj.text ?? EMPTY) : null
}
export function textParas(): { text: ShapeText; para: TextPara } | null {
  const now = useTextEditing.getState().now, text = now?.text ?? (selectedParts().filter(hasText).at(-1) as { obj: ShapeDef } | undefined)?.obj.text
  if (!now && !selectedParts().some(hasText)) return null
  if (!text) return { text: EMPTY, para: EMPTY.paras[0] }
  let at = 0
  for (const p of text.paras) { at += p.runs.reduce((n, r) => n + r.text.length, 0) + 1; if (!now || now.range[0] < at) return { text, para: p } }
  return { text, para: text.paras[0] ?? EMPTY.paras[0] }
}
/** Format characters: those selected in the text being edited, else all text of the selected shapes. False when there is no text to format. */
export function formatText(label: string, patch: LookPatch | ((l: TextLook) => LookPatch)): boolean {
  const look = textLook()
  if (!look) return false
  const p = typeof patch === 'function' ? patch(look) : patch
  if (textEditor.current) textEditor.current.look(p)
  else changeShapes(label, (s) => (hasText({ kind: 'shape', obj: s }) ? { text: setLook(s.text ?? EMPTY, p) } : null))
  return true
}
export function formatParas(label: string, patch: Partial<Omit<TextPara, 'runs'>>): boolean {
  if (!textLook()) return false
  if (textEditor.current) textEditor.current.paras(patch)
  else changeShapes(label, (s) => (hasText({ kind: 'shape', obj: s }) ? { text: setParas(s.text ?? EMPTY, patch) } : null))
  return true
}
/** Change how text sits in its shape. Ends typing first, so that nothing typed is lost. */
export function formatTextBox(label: string, patch: Partial<Omit<ShapeText, 'paras'>>): boolean {
  if (!textLook()) return false
  textEditor.current?.close()
  changeShapes(label, (s) => (hasText({ kind: 'shape', obj: s }) ? { text: given({ ...(s.text ?? EMPTY), ...patch }) } : null))
  return true
}
function given<T extends object>(o: T): T { for (const k of Object.keys(o) as (keyof T)[]) if (o[k] === undefined) delete o[k]; return o }

export function editText(sheetId: string, id: string, opts: { typed?: string; all?: boolean; at?: { x: number; y: number } } = {}): boolean {
  const r = objects.findObject(doc().wb, sheetId, id)
  if (!r || !hasText(r) || (r.obj as ShapeDef).textLink) return false
  if (useObjects.getState().selected?.id !== id || useObjects.getState().ids.length > 1) useObjects.getState().select({ sheetId, id, kind: 'shape' })
  useObjects.setState({ editing: { sheetId, id, ...opts } })
  return true
}

// ---------------------------------------------------------------------------
// copies
// ---------------------------------------------------------------------------

/** How far a copy is put from the original, px at zoom 1. */
const BESIDE = 20

/** Copy (or cut) the selected objects into the object clipboard. Supersedes copied cells. */
export function copySelected(cut: boolean): boolean {
  const s = selectedObjects()
  if (!s) return false
  const { wb } = doc(), ids = s.refs.map((r) => r.obj.id)
  try {
    const copied = objects.copyObjects(wb, s.sheetId, ids)
    const marker = `\u2063Cellar ${s.refs.length > 1 ? 'objects' : s.refs[0].kind === 'image' ? 'picture' : s.refs[0].kind} ${Math.random().toString(36).slice(2, 10)}`
    if (cut) objects.deleteObjects(wb, s.sheetId, ids, { label: 'Cut' })
    useObjects.setState({ clipboard: { objects: copied, sheetId: s.sheetId, cut, pastes: 0, marker } })
    if (useUi.getState().clip) useUi.getState().set({ clip: null })
    // Put a marker on the system clipboard: if it changes, something newer was copied elsewhere.
    void globalThis.navigator?.clipboard?.writeText?.(marker).catch(() => {})
  } catch (e) { say(e) }
  return true
}

/** Paste the object clipboard onto the active sheet. Works with nothing selected (after a cut). */
export function pasteObject(): boolean {
  const clip = useObjects.getState().clipboard
  if (!clip) return false
  const { wb, sheetId, sheet, sel } = doc(), seed = newId('object'), n = clip.pastes + 1
  const axes = sheetAxes(sheet), to = !clip.cut && clip.sheetId === sheetId ? { by: { x: BESIDE * n, y: BESIDE * n } } : { at: { x: axes.cols.offset(sel.active.col), y: axes.rows.offset(sel.active.row) } }
  objects.pasteObjects(wb, sheetId, clip.objects, to, seed)
  useObjects.setState({ clipboard: { ...clip, pastes: n } })
  selectCopies(sheetId, clip.objects, seed)
  return true
}
/** Ids of pasted objects are known beforehand (commands/objects.ts). */
function selectCopies(sheetId: string, copied: ReturnType<typeof objects.copyObjects>, seed: string): void {
  const all = copied.items, inside = new Set(all.map((c) => c.ref.obj.id))
  const top = all.flatMap((c, i) => (c.ref.obj.group === undefined || !inside.has(c.ref.obj.group) ? [{ id: all.length === 1 ? seed : `${seed}-${i}`, kind: c.ref.kind }] : []))
  if (top.length) selectMade(sheetId, top.map((t) => t.id), top[top.length - 1].kind)
}

/** Is the object clipboard still the most recent copy (system clipboard unchanged)? */
export async function objectClipboardCurrent(): Promise<boolean> {
  const clip = useObjects.getState().clipboard
  if (!clip) return false
  const cb = globalThis.navigator?.clipboard
  if (!cb?.readText) return true
  try {
    const text = await cb.readText()
    if (text === clip.marker) return true
    useObjects.setState({ clipboard: null })
    return false
  } catch {
    return true
  }
}

export function duplicateSelected(by: { x: number; y: number } = { x: BESIDE, y: BESIDE }): void {
  const s = selectedObjects()
  if (!s) return
  const { wb } = doc(), ids = s.refs.map((r) => r.obj.id), seed = newId('object')
  attempt(() => {
    const copied = objects.copyObjects(wb, s.sheetId, ids)
    objects.duplicateObjects(wb, s.sheetId, ids, by, seed)
    selectCopies(s.sheetId, copied, seed)
  })
}

export function deleteSelected(): void {
  const s = selectedObjects()
  if (s) attempt(() => objects.deleteObjects(doc().wb, s.sheetId, s.refs.map((r) => r.obj.id)))
  focusGrid()
}

// ---------------------------------------------------------------------------
// arranging
// ---------------------------------------------------------------------------

export function groupSelected(): void {
  const s = selectedObjects()
  if (!s) return
  const { wb } = doc(), id = newId('shape')
  // The command would say so too, but only on the host.
  const why = objects.cannotGroup(wb, s.sheetId, s.refs.map((r) => r.obj.id))
  if (why) return say(why)
  attempt(() => { objects.groupObjects(wb, s.sheetId, s.refs.map((r) => r.obj.id), id); selectMade(s.sheetId, [id], 'shape') })
}
export const isGroup = (r: ObjectRef): boolean => isShape(r) && r.obj.kind === 'group'
export function ungroupSelected(): void {
  const s = selectedObjects(), groups = s?.refs.filter(isGroup).map((r) => r.obj.id) ?? []
  if (!s || !groups.length) return
  const { wb } = doc(), rest = s.refs.filter((r) => !isGroup(r)).map((r) => r.obj.id), members = objects.sheetObjects(wb, s.sheetId).filter((r) => groups.includes(r.obj.group ?? '')).map((r) => r.obj.id)
  attempt(() => { objects.ungroupObjects(wb, s.sheetId, groups); selectIds(s.sheetId, [...rest, ...members]) })
}
export function orderSelected(action: ZOrderAction): void {
  const s = selectedObjects()
  if (s) attempt(() => objects.reorderObjects(doc().wb, s.sheetId, s.refs.map((r) => r.obj.id), action))
}
export function alignSelected(action: AlignAction): void {
  const s = selectedObjects()
  if (s) attempt(() => objects.alignObjects(doc().wb, s.sheetId, s.refs.map((r) => r.obj.id), action))
}
/** Controls and slicers do not turn, nor do the groups they are in. */
export const canTurn = (r: ObjectRef): boolean => r.kind !== 'chart' && !uprightOf(doc().wb.getSheet(doc().sheetId)?.props.shapes ?? []).has(r.obj.id)
export function turnSelected(how: number | 'flipH' | 'flipV'): void {
  const s = selectedObjects(), ok = new Set(s?.refs.filter(canTurn).map((r) => r.obj.id))
  if (!s || !ok.size) return
  // Mirroring what is turned turns it the other way.
  const to = (p: Place): Partial<Place> => (typeof how === 'number' ? { rot: p.rot + how } : { [how]: !p[how], rot: (360 - p.rot) % 360 })
  attempt(() => objects.updateObjects(doc().wb, s.sheetId, selectedPlaces().filter((p) => ok.has(p.id)).map(({ id, place }) => ({ id, place: to(place) })), { label: typeof how === 'number' ? 'Rotate' : how === 'flipH' ? 'Flip horizontal' : 'Flip vertical' }))
}
export function nudge(dx: number, dy: number): void { changePlaces('Move object', (p) => ({ x: p.x + dx, y: p.y + dy })) }
/** Select every object of the sheet that shows. */
export function selectAllObjects(): void {
  const { wb, sheetId } = doc()
  selectIds(sheetId, objects.sheetObjects(wb, sheetId).filter((r) => r.obj.group === undefined && !r.obj.hidden).map((r) => r.obj.id))
}

/** Format pane of what is selected: the chart's own, or the one for shapes and pictures. */
export function openObjectFormat(): void {
  const s = selectedObjects()
  if (!s) return
  if (s.refs.length === 1 && s.refs[0].kind === 'chart') openFormat()
  else { useCharts.setState({ pane: false }); useObjects.setState({ pane: 'format' }) }
}

// ---------------------------------------------------------------------------
// keys
// ---------------------------------------------------------------------------

type Key = Pick<KeyboardEvent, 'key' | 'code' | 'shiftKey' | 'ctrlKey' | 'metaKey' | 'altKey' | 'preventDefault' | 'stopPropagation'>
/** A key pressed while objects are selected. Returns true when the focus belongs on the objects afterwards. */
export function objectKeyDown(e: Key, sheetId: string): boolean {
  const s = selectedObjects()
  if (!s) return false
  const { wb } = doc(), mod = modKey(e), only = s.refs.length === 1 ? s.refs[0] : null, k = e.key.toLowerCase()
  const stop = () => { e.preventDefault(); e.stopPropagation() }
  const cur = only?.kind === 'chart' ? currentChart() : null, inside = !!cur && cur.element !== 'area'
  const chartSheet = !!wb.getSheet(sheetId)?.props.chartSheet
  if (only && isShape(only) && only.obj.slicer && slicerKey(e, only.obj.id)) { stop(); return !inSlicer(only.obj.id) }
  if (e.key === 'Delete' || e.key === 'Backspace') {
    stop()
    if (inside) { deleteSelectedElement(); return true }
    if (!chartSheet) deleteSelected()
    return chartSheet
  }
  if (e.key === 'Escape') {
    stop()
    if (inside) { selectElement('area'); return true }
    if (chartSheet) return true
    // From a member of a group to the group, then to the cells.
    const up = only?.obj.group
    if (up !== undefined) { selectIds(sheetId, [up]); return true }
    useObjects.getState().select(null)
    focusGrid()
    return false
  }
  if (e.key.startsWith('Arrow')) {
    const right = e.key === 'ArrowRight', left = e.key === 'ArrowLeft', down = e.key === 'ArrowDown', dx = right ? 1 : left ? -1 : 0, dy = down ? 1 : e.key === 'ArrowUp' ? -1 : 0
    stop()
    if (cur && (inside || chartSheet)) { if (!inside) selectElement('plot'); else stepElement(e.key as 'ArrowUp'); return true }
    if (e.altKey) { if (dx) turnSelected(dx * (mod ? 1 : 15)); return true }
    // The axes of the sheet at other zooms are rounded; places are always at zoom 1.
    const step = mod ? 1 : 8
    if (e.shiftKey) changePlaces('Resize object', (p) => ({ w: Math.max(1, p.w + dx * step), h: Math.max(1, p.h - dy * step), y: p.y }))
    else nudge(dx * step, dy * step)
    return true
  }
  if (mod && !e.altKey && !e.shiftKey && k === '1') { stop(); openObjectFormat(); return true }
  if (chartSheet && (e.key === 'Tab' || (mod && !e.altKey && ['d', 'x', 'v', 'a'].includes(k)))) { stop(); return true }
  if (mod && !e.altKey && !e.shiftKey) {
    if (k === 'd') { stop(); duplicateSelected(); return true }
    if (k === 'c') { stop(); copySelected(false); return true }
    if (k === 'x') { stop(); copySelected(true); focusGrid(); return false }
    if (k === 'a') { stop(); selectAllObjects(); return true }
    if (k === 'v' && useObjects.getState().clipboard) { stop(); pasteObject(); return true }
  }
  if (mod && e.altKey && !e.shiftKey && k === 'g') { stop(); groupSelected(); return true }
  if (e.key === 'Tab') {
    // Cycle through the sheet's objects like Excel; inside a group through its members.
    stop()
    const g = only?.obj.group, all = objects.sheetObjects(wb, sheetId).filter((o) => o.obj.group === g && !o.obj.hidden), last = s.refs[s.refs.length - 1].obj.id
    const next = all[(all.findIndex((o) => o.obj.id === last) + (e.shiftKey ? all.length - 1 : 1)) % all.length]
    if (next) useObjects.getState().select({ sheetId, id: next.obj.id, kind: next.kind })
    return true
  }
  if (e.key === 'Enter' && cur) {
    stop()
    if (cur.element === 'title' || parseElement(cur.element).kind === 'axisTitle') useCharts.setState({ typing: cur.element })
    else openFormat()
    return false
  }
  if (only && hasText(only) && !mod && !e.altKey) {
    if (e.key === 'Enter' || e.key === 'F2') { stop(); editText(sheetId, only.obj.id, { all: e.key === 'Enter' }); return false }
    // Typing goes into the shape.
    if (e.key.length === 1 && isShape(only) && only.obj.kind === 'shape') { stop(); editText(sheetId, only.obj.id, { typed: e.key }); return false }
  }
  return false
}

// ---------------------------------------------------------------------------
// menu
// ---------------------------------------------------------------------------

const item = (label: string, command: string, arg?: unknown, shortcut?: string): MenuItem => ({ label, command, arg, shortcut })
export const orderItems = (): MenuItem[] => [item('Bring Forward', 'object.order', 'forward'), item('Bring to Front', 'object.order', 'front'), { separator: true }, item('Send Backward', 'object.order', 'backward'), item('Send to Back', 'object.order', 'back')]
export const alignItems = (): MenuItem[] => {
  const n = selectedObjects()?.refs.length ?? 0, a = (label: string, how: AlignAction, least = 2): MenuItem => ({ label, disabled: n < least, action: () => alignSelected(how) })
  return [a('Align Left', 'left'), a('Align Center', 'center'), a('Align Right', 'right'), { separator: true }, a('Align Top', 'top'), a('Align Middle', 'middle'), a('Align Bottom', 'bottom'), { separator: true }, a('Distribute Horizontally', 'distributeH', 3), a('Distribute Vertically', 'distributeV', 3)]
}
export const turnItems = (): MenuItem[] => [item('Rotate Right 90°', 'object.turn', 90), item('Rotate Left 90°', 'object.turn', -90), { separator: true }, item('Flip Vertical', 'object.turn', 'flipV'), item('Flip Horizontal', 'object.turn', 'flipH')]
export const groupItems = (): MenuItem[] => [item('Group', 'object.group', undefined, 'Mod+Alt+G'), item('Ungroup', 'object.ungroup')]
export const placementItems = (): MenuItem[] => {
  const now = placementNow(), p = (label: string, to: Placement): MenuItem => ({ label, checked: now === to, action: () => setPlacement(to) })
  return [p('Move and size with cells', 'moveAndSize'), p("Move but don't size with cells", 'move'), p("Don't move or size with cells", 'free')]
}

/** What the menu of selected objects starts with, and what it ends with. */
export function commonItems(): { edit: MenuItem[]; arrange: MenuItem[] } {
  const s = selectedObjects()
  if (!s) return { edit: [], arrange: [] }
  const link = s.refs.length === 1 && s.refs[0].kind !== 'chart' ? (s.refs[0].obj as ShapeDef).link : undefined, one = s.refs.length === 1 && s.refs[0].kind !== 'chart'
  return {
    edit: [item('Cut', 'edit.cut', undefined, 'Mod+X'), item('Copy', 'edit.copy', undefined, 'Mod+C'), item('Duplicate', 'object.duplicate', undefined, 'Mod+D'), item('Delete', 'object.delete', undefined, 'Delete')],
    arrange: [
      { label: 'Group', submenu: groupItems() }, { label: 'Order', submenu: orderItems() }, ...(s.refs.length > 1 ? [{ label: 'Align', submenu: alignItems() }] : []), ...(s.refs.some(canTurn) ? [{ label: 'Rotate', submenu: turnItems() }] : []),
      { label: 'Properties', submenu: placementItems() }, item('Selection Pane…', 'object.selectionPane'),
      ...(one ? [{ separator: true } as MenuItem, item(link ? 'Edit Link…' : 'Link…', 'object.link'), ...(link ? [item('Open Link', 'object.openLink'), item('Remove Link', 'object.removeLink')] : []), item('Edit Alt Text…', 'object.altText')] : [])
    ]
  }
}
/** Menu for shapes, pictures, groups, and several objects at once. */
export function objectMenu(): MenuItem[] {
  const s = selectedObjects()
  if (!s) return []
  const { edit, arrange } = commonItems(), one = s.refs.length === 1 ? s.refs[0] : null, shape = one && isShape(one) ? one.obj : null
  return [
    ...edit, { separator: true },
    ...(one && hasText(one) && !shape!.textLink ? [{ label: 'Edit Text', shortcut: 'F2', action: () => void editText(s.sheetId, shape!.id) } as MenuItem] : []),
    ...(shape?.slicer ? [...slicerItems(), { separator: true } as MenuItem] : []),
    ...arrange,
    ...(one?.kind === 'image' ? [{ separator: true } as MenuItem, ...((one.obj as ImageDef).source ? [] : [item('Place in Cell', 'picture.placeInCell')]), item('Reset Picture Size', 'picture.resetSize')] : []),
    ...(one && one.kind !== 'chart' ? [{ separator: true } as MenuItem, item('Assign Action…', 'automate.assign', { sheetId: s.sheetId, id: one.obj.id })] : []),
    { separator: true },
    ...(shape?.kind === 'control' ? [item('Format Control…', 'control.format')] : [{ label: one?.kind === 'image' ? 'Format Picture…' : s.refs.length > 1 ? 'Format Objects…' : shape?.kind === 'other' || shape?.slicer ? 'Size and Properties…' : 'Format Shape…', shortcut: 'Mod+1', action: openObjectFormat }])
  ]
}
