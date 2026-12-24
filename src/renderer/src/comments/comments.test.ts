import { beforeEach, describe, expect, it } from 'vitest'
import { Workbook } from '@core/model/workbook'
import { cellKey } from '@core/model/address'
import { useDoc } from '../state/doc'
import { useSettings } from '../state/settings'
import { useUi } from '../state/ui'
import { isEnabled, run } from '../commands/registry'
import { selectCell } from '../commands/nav'
import { editPost, postComment, registerCommentActions, removePost, saveNote } from './actions'
import { hereNow, setDraft, useComments } from './state'

registerCommentActions()
const at = (row: number, col: number) => selectCell({ row, col }, false)

describe('comments and notes in the window', () => {
  let wb: Workbook
  const on = (row: number, col: number) => wb.sheets[0].comments.get(cellKey(row, col))
  beforeEach(() => {
    wb = new Workbook()
    useDoc.getState().setWorkbook(wb)
    useUi.setState({ editing: null, dialog: null, clip: null })
    useSettings.setState({ userName: '' })
    useComments.setState({ pane: false, card: null, note: null, drafts: {} })
  })

  it('writes, answers, changes, resolves and deletes a thread, signed with the name of the settings', () => {
    at(3, 1)
    run('comments.new')
    const card = useComments.getState().card!
    expect(card).toMatchObject({ row: 3, col: 1, write: true })
    setDraft(card, 'First')
    expect(postComment(card, 'First')).toBe(true)
    expect(useComments.getState().drafts).toEqual({})
    expect(postComment(card, '  ')).toBe(false)
    useSettings.setState({ userName: 'Ada' })
    postComment(card, 'Second')
    expect(on(3, 1)).toMatchObject({ author: 'Author', text: 'First', replies: [{ author: 'Ada', text: 'Second' }] })
    const reply = on(3, 1)!.replies![0].id!
    editPost(card, reply, 'Second, better')
    expect(on(3, 1)!.replies![0].text).toBe('Second, better')
    run('comments.resolve')
    expect(on(3, 1)!.done).toBe(true)
    expect(isEnabled('comments.reply')).toBe(false)
    run('comments.resolve')
    removePost(card, reply)
    expect(on(3, 1)).not.toHaveProperty('replies')
    run('comments.delete')
    expect(on(3, 1)).toBeUndefined()
    // Each was one step.
    for (let i = 0; i < 3; i++) wb.undo()
    expect(on(3, 1)).toMatchObject({ done: true, replies: [{ text: 'Second, better' }] })
  })

  it('keeps notes and comments apart, and turns one into the other', () => {
    at(1, 1)
    run('notes.edit')
    expect(useComments.getState().note).toMatchObject({ row: 1, col: 1, edit: true })
    saveNote(hereNow(), 'Author: to check')
    expect(isEnabled('comments.resolve')).toBe(false)
    run('notes.toggle')
    expect(on(1, 1)).toMatchObject({ author: 'Author', visible: true })
    run('notes.convert')
    expect(on(1, 1)).toMatchObject({ author: 'Author', text: 'to check' })
    expect(on(1, 1)).not.toHaveProperty('visible')
    expect(isEnabled('notes.delete')).toBe(false)
    expect(isEnabled('comments.reply')).toBe(true)
  })

  it('goes through the comments of all sheets, and closes a card when another cell is chosen', () => {
    const post = (row: number) => { at(row, 0); postComment(hereNow(), `on ${row}`) }
    post(2); post(7)
    at(0, 0)
    run('comments.next'); expect(useDoc.getState().selection.active).toEqual({ row: 2, col: 0 })
    run('comments.next'); expect(useComments.getState().card).toMatchObject({ row: 7 })
    run('comments.next'); expect(useDoc.getState().selection.active.row).toBe(2)
    run('comments.prev'); expect(useDoc.getState().selection.active.row).toBe(7)
    at(9, 9)
    expect(useComments.getState().card).toBeNull()
  })
})
