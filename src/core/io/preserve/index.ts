/**
 * File content the model does not hold: kept at import, written back on save. See README.md here.
 * This file is what the rest of the app (and features taking something over) use.
 */
import type { Workbook } from '../../model/workbook'
import { CLAIMED, relKind } from './claims'
import { inflateRaw } from './parts'
import type { PreservedAnchor, PreservedPackage, PreservedRel } from './types'

export { saveLosses, fileFacts, lossText, type SaveLoss, type FileFacts } from './losses'
export type { FileFormat } from './save'
export type { PreservedPackage, PreservedSheet, PreservedAnchor, PreservedPart, PreservedRel } from './types'
export { CLAIMED, relKind }

/** Parts below a sheet (or, with no sheet, the workbook) of a relationship kind such as 'pivotTable'. */
export function keptParts(wb: Workbook, sheetId: string | null, kind: string): string[] {
  const rels = sheetId === null ? wb.preserved?.book.rels : wb.preserved?.sheets.get(sheetId)?.rels
  return (rels ?? []).flatMap((r) => (relKind(r.type) === kind && r.part ? [r.part] : []))
}
/** The parts a kept part points at, by relationship kind and id. */
export const keptRels = (wb: Workbook, part: string): readonly PreservedRel[] => wb.preserved?.parts.get(part)?.rels ?? []
export async function keptText(wb: Workbook, part: string): Promise<string | undefined> {
  const p = wb.preserved?.parts.get(part)
  return p && new TextDecoder().decode(await inflateRaw(p))
}

/*
 * Taking over: call these while importing (or when a feature first reads the content), right after
 * the content is in the model. From then on the writer for the model has to produce it.
 */

/**
 * A package part now lives in the model: it, everything only it used, and every element that points
 * at it are no longer written.
 */
export function claimPart(wb: Workbook, part: string): void {
  const p = wb.preserved
  if (!p) return
  const without = (rels: PreservedRel[]) => { for (let i = rels.length - 1; i >= 0; i--) if (rels[i].part === part) rels.splice(i, 1) }
  for (const list of relLists(p)) without(list)
  for (const x of p.parts.values()) without(x.rels)
  p.book.foreign = p.book.foreign.filter((f) => f.rel.part !== part)
  prune(p)
}

/** An element of a worksheet (or, with null, of the workbook) now lives in the model. */
export function claimElement(wb: Workbook, sheetId: string | null, tag: string): void {
  const p = wb.preserved
  if (!p) return
  if (sheetId === null) p.book.elements = p.book.elements.filter((e) => e.tag !== tag)
  else {
    const s = p.sheets.get(sheetId)
    if (s) { s.opaque = s.opaque.filter((e) => e.tag !== tag); s.merge = s.merge.filter((e) => e.tag !== tag) }
  }
}

/** An <ext> of a worksheet's extLst, by its uri. */
export function claimExt(wb: Workbook, sheetId: string, uri: string): void {
  const s = wb.preserved?.sheets.get(sheetId)
  if (s) s.ext = s.ext.filter((x) => x.uri.toUpperCase() !== uri.toUpperCase())
}

/**
 * Drawing objects now in the model. Returns them; give the model object the anchor's `z`, which is
 * its place among pictures, charts and what stays preserved.
 */
export function claimDrawingObjects(wb: Workbook, sheetId: string, test: (a: Extract<PreservedAnchor, { kind: 'opaque' }>) => boolean): Extract<PreservedAnchor, { kind: 'opaque' }>[] {
  const d = wb.preserved?.sheets.get(sheetId)?.drawing
  if (!d) return []
  const taken = d.anchors.filter((a): a is Extract<PreservedAnchor, { kind: 'opaque' }> => a.kind === 'opaque' && test(a))
  d.anchors = d.anchors.filter((a) => !taken.includes(a as never))
  // Relationships only the taken objects used go with them.
  const left = d.anchors.map((a) => a.xml).join('\n')
  d.rels = d.rels.filter((r) => left.includes(`"${r.id}"`))
  prune(wb.preserved!)
  return taken
}

/** Where kept objects of a sheet's drawing are in the stacking order (`z`): ours go around them. */
export const keptObjectLayers = (wb: Workbook, sheetId: string): number[] =>
  wb.preserved?.sheets.get(sheetId)?.drawing?.anchors.flatMap((a) => (a.kind === 'opaque' ? [a.z] : [])) ?? []

function relLists(p: PreservedPackage): PreservedRel[][] {
  return [p.rootRels, p.book.rels, ...[...p.sheets.values()].flatMap((s) => [s.rels, s.drawing?.rels ?? [], s.vml?.rels ?? [], ...s.tables.map((t) => t.rels)])]
}

/** Forget parts nothing refers to any more. */
function prune(p: PreservedPackage): void {
  const live = new Set<string>()
  const visit = (name: string | undefined) => {
    if (name === undefined || live.has(name)) return
    live.add(name)
    for (const r of p.parts.get(name)?.rels ?? []) visit(r.part)
  }
  for (const list of relLists(p)) for (const r of list) visit(r.part)
  for (const f of p.book.foreign) visit(f.rel.part)
  visit(p.theme)
  for (const name of [...p.parts.keys()]) if (!live.has(name)) p.parts.delete(name)
}
