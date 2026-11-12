/** Ribbon dropdowns: clicking the button that opened a menu again closes it (a toggle). */
import { beforeEach, describe, expect, it } from 'vitest'
import { useUi } from '../state/ui'
import { openMenu } from './menus'

const items = [{ label: 'One', action: () => {} }]
const button = () => ({}) as HTMLElement

describe('openMenu', () => {
  beforeEach(() => useUi.getState().set({ menu: null }))

  it('a second click on the same button closes its menu', () => {
    const b = button()
    openMenu(10, 20, items, b)
    expect(useUi.getState().menu?.anchor).toBe(b)
    openMenu(10, 20, items, b)
    expect(useUi.getState().menu).toBeNull()
    openMenu(10, 20, items, b)
    expect(useUi.getState().menu).not.toBeNull()
  })

  it('another button switches to its own menu', () => {
    const a = button()
    const b = button()
    openMenu(10, 20, items, a)
    openMenu(30, 20, items, b)
    expect(useUi.getState().menu?.anchor).toBe(b)
    expect(useUi.getState().menu?.x).toBe(30)
  })

  it('menus without a button (right-click) always open', () => {
    openMenu(10, 20, items)
    openMenu(40, 50, items)
    expect(useUi.getState().menu).toMatchObject({ x: 40, y: 50 })
  })
})
