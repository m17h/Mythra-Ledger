import { describe, expect, it } from 'vitest'
import * as cmd from '.'
import { pasteSpecial } from './pasteSpecial'
import { createEngine } from '../engine'
import { commentsOf, commentText, noteRect } from '../comments'
import { cellKey, parseAddress, parseRange } from '../model/address'
import { Workbook } from '../model/workbook'
import type { Comment } from '../model/types'
import { sheetAxes } from '../shapes/place'

const at = (a: string) => parseAddress(a)!
const R = (r: string) => parseRange(r)!
const post = (n: number, text: string, author = 'Ada') => ({ id: `{0000000${n}-0000-4000-8000-000000000000}`, author, text, date: `2026-01-0${n}T10:00:00.00Z` })
function book() {
  const wb = new Workbook(); createEngine(wb)
  const s = wb.sheets[0]
  const get = (a: string, sheet = s): Comment | undefined => sheet.comments.get(cellKey(at(a).row, at(a).col))
  return { wb, s, get }
}

describe('comments', () => {
  it('are written, replied to, edited, resolved, reopened and deleted, one step each', () => {
    const { wb, s, get } = book()
    cmd.addComment(wb, s.id, at('B2'), post(1, 'Is this right? \n'))
    cmd.replyToComment(wb, s.id, at('B2'), post(2, 'Yes', 'Lin'))
    expect(get('B2')).toEqual({ ...post(1, 'Is this right?'), replies: [post(2, 'Yes', 'Lin')] })
    expect(commentText(get('B2')!)).toBe('Ada: Is this right?\nLin: Yes')
    cmd.editComment(wb, s.id, at('B2'), post(2, '').id, 'Yes!')
    cmd.resolveComment(wb, s.id, at('B2'), true)
    expect(get('B2')).toMatchObject({ done: true, replies: [{ text: 'Yes!' }] })
    expect(() => cmd.replyToComment(wb, s.id, at('B2'), post(3, 'Late'))).toThrow('Reopen')
    cmd.resolveComment(wb, s.id, at('B2'), false)
    expect(get('B2')).not.toHaveProperty('done')
    cmd.deleteComment(wb, s.id, at('B2'), post(2, '').id)
    expect(get('B2')).toEqual(post(1, 'Is this right?'))
    cmd.deleteComment(wb, s.id, at('B2'))
    expect(get('B2')).toBeUndefined()
    wb.undo(); wb.undo()
    expect(get('B2')!.replies).toHaveLength(1)
    for (let i = 0; i < 5; i++) wb.undo()
    expect(s.comments.size).toBe(0)
    expect(wb.canUndo).toBe(false)
  })

  it('refuse what makes no sense', () => {
    const { wb, s } = book()
    expect(() => cmd.addComment(wb, s.id, at('A1'), post(1, '  '))).toThrow('text')
    cmd.addComment(wb, s.id, at('A1'), post(1, 'One'))
    expect(() => cmd.addComment(wb, s.id, at('A1'), post(2, 'Two'))).toThrow('reply to it')
    expect(() => cmd.setNote(wb, s.id, at('A1'), 'note')).toThrow('has a comment')
    cmd.setNote(wb, s.id, at('A2'), 'note', 'Ada')
    expect(() => cmd.addComment(wb, s.id, at('A2'), post(2, 'Two'))).toThrow('Convert')
    expect(() => cmd.replyToComment(wb, s.id, at('A2'), post(2, 'Two'))).toThrow('no comment on A2')
    expect(() => cmd.setNoteBox(wb, s.id, at('A1'), { dx: 0, dy: 0, w: 9, h: 9 })).toThrow('no note on A1')
  })

  it('follow their cells, and copies get ids of their own', () => {
    const { wb, s, get } = book()
    cmd.setRangeInputs(wb, s.id, at('A1'), [['3'], ['1'], ['2']])
    cmd.addComment(wb, s.id, at('A1'), post(1, 'three'))
    cmd.replyToComment(wb, s.id, at('A1'), post(2, 'reply'))
    cmd.setNote(wb, s.id, at('A2'), 'one')
    cmd.sortRange(wb, s.id, R('A1:A3'), [{ col: 0 }])
    expect(get('A3')).toMatchObject({ text: 'three', id: post(1, '').id })
    expect(get('A1')).toEqual({ text: 'one' })
    cmd.insertRows(wb, s.id, 0, 2)
    cmd.insertCols(wb, s.id, 0, 1)
    expect(get('B5')?.id).toBe(post(1, '').id)
    // Copies.
    cmd.pasteRange(wb, s.id, R('D1:D2'), cmd.snapshotRange(wb, s.id, R('B5')))
    const [one, two] = [get('D1')!, get('D2')!]
    expect(one).toMatchObject({ text: 'three', author: 'Ada', replies: [{ text: 'reply' }] })
    pasteSpecial(wb, s.id, R('E1'), cmd.snapshotRange(wb, s.id, R('B5')), { what: 'comments' })
    const copy = cmd.duplicateSheet(wb, s.id)
    const ids = [...commentsOf(s, 'comment'), ...commentsOf(copy, 'comment')].flatMap((c) => [c.comment.id!, ...c.comment.replies!.map((r) => r.id!)])
    expect(ids).toHaveLength(16)
    expect(new Set(ids).size).toBe(16)
    expect(ids.every((id) => /^\{[0-9A-F]{8}(-[0-9A-F]{4}){3}-[0-9A-F]{12}\}$/.test(id))).toBe(true)
    expect(two.id).not.toBe(one.id)
    // Cutting moves the comment itself.
    cmd.moveRange(wb, s.id, R('B5'), s.id, at('H9'))
    expect(get('H9')?.id).toBe(post(1, '').id)
    expect(get('B5')).toBeUndefined()
    cmd.clearRange(wb, s.id, R('H9'), 'comments')
    expect(get('H9')).toBeUndefined()
  })
})

describe('notes', () => {
  it('are written, moved, shown and removed', () => {
    const { wb, s, get } = book()
    cmd.setNote(wb, s.id, at('C3'), 'Look here', ' Ada ')
    expect(get('C3')).toEqual({ author: 'Ada', text: 'Look here' })
    const axes = sheetAxes(s), w = s.props.defaultColWidth, h = s.props.defaultRowHeight
    expect(noteRect(get('C3')!, 2, 2, axes)).toEqual({ x: 3 * w + 15, y: 2 * h - 10, w: 144, h: 79 })
    cmd.setNoteBox(wb, s.id, at('C3'), { dx: 40, dy: 5, w: 200, h: 3 })
    expect(get('C3')!.box).toEqual({ dx: 40, dy: 5, w: 200, h: 16 })
    expect(cmd.showNotes(wb, s.id, undefined, true)).toBe(1)
    expect(cmd.showNotes(wb, s.id, undefined, true)).toBe(0)
    cmd.setNote(wb, s.id, at('C3'), 'Look there')
    expect(get('C3')).toEqual({ author: 'Ada', text: 'Look there', box: { dx: 40, dy: 5, w: 200, h: 16 }, visible: true })
    cmd.showNotes(wb, s.id, [at('C3')], false)
    expect(get('C3')).not.toHaveProperty('visible')
    cmd.setNote(wb, s.id, at('C3'), '')
    expect(get('C3')).toBeUndefined()
  })

  it('keep the formatting of what stays when the text is edited', () => {
    const { wb, s, get } = book(), text = 'Ada: look'
    wb.setComment(s.id, 0, 0, { text, rich: { of: '', runs: [{ at: 0, font: { bold: true } }, { at: 4, font: { size: 9 } }] } })
    cmd.setNote(wb, s.id, at('A1'), 'Ada: look again')
    expect(get('A1')!.rich!.runs).toEqual([{ at: 0, font: { bold: true } }, { at: 4, font: { size: 9 } }])
    cmd.setNote(wb, s.id, at('A1'), 'look again')
    expect(get('A1')!.rich!.runs).toEqual([{ at: 0, font: { size: 9 } }])
  })

  it('become comments, without the name they begin with', () => {
    const { wb, s, get } = book()
    cmd.setNote(wb, s.id, at('A1'), 'Ada:\nlook', 'Ada')
    cmd.setNote(wb, s.id, at('A2'), 'plain')
    cmd.showNotes(wb, s.id, [at('A1')], true)
    expect(cmd.convertNotes(wb, s.id, undefined, post(1, '').date)).toBe(2)
    expect(get('A1')).toEqual({ author: 'Ada', text: 'look', date: post(1, '').date, id: expect.stringMatching(/^\{.{36}\}$/) })
    expect(get('A2')!.id).not.toBe(get('A1')!.id)
    wb.undo()
    expect(get('A1')).toMatchObject({ visible: true, text: 'Ada:\nlook' })
  })
})
