import { describe, expect, it, vi } from 'vitest'
const mock = vi.hoisted(() => ({ focused: undefined as any, menu: undefined as any, command: vi.fn() }))
vi.mock('electron', () => ({
  app: { on: vi.fn(), isPackaged: true, name: 'Cellar' }, BrowserWindow: { getFocusedWindow: () => mock.focused }, shell: {},
  Menu: {
    buildFromTemplate: (template: any[]) => {
      const entries = new Map<string, any>()
      const walk = (items: any[]) => { for (const item of items) { if (item.id) entries.set(item.id, item); if (Array.isArray(item.submenu)) walk(item.submenu) } }
      walk(template); return { getMenuItemById: (id: string) => entries.get(id) }
    },
    setApplicationMenu: (menu: any) => { mock.menu = menu }, getApplicationMenu: () => mock.menu
  }
}))
vi.mock('./io/session', () => ({ getRecentFiles: () => [], openInWindow: vi.fn(), commandInWindow: mock.command }))
import { installMenu } from './menu'
describe('native menus without a document window (macOS last-window lifecycle)', () => {
  it('keeps New and Open functional, and disables document-only commands', () => {
    const window = { id: 1 }, create = vi.fn(() => window as any)
    installMenu(create)
    const item = (command: string) => mock.menu.getMenuItemById(`cellar:${command}`)
    expect(item('file.save').enabled).toBe(false)
    expect(item('edit.copy').enabled).toBe(false)
    expect(item('file.new').enabled).toBe(true)
    item('file.new').click(); expect(create).toHaveBeenCalledOnce()
    expect(item('file.open').enabled).toBe(true)
    item('file.open').click(); expect(mock.command).toHaveBeenLastCalledWith(window, 'file.open')
    mock.focused = window; installMenu(create)
    expect(item('file.save').enabled).toBe(true)
    item('file.save').click(); expect(mock.command).toHaveBeenLastCalledWith(window, 'file.save')
  })
})
