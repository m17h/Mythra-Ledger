/** View > Window: new windows, arranging them, side by side, and going from one to another. */
import type { WindowEntry } from '../../../shared/views'
import { register } from '../commands/registry'
import { isDocumentLoading } from '../files/loadingState'
import { useUi } from '../state/ui'
import { openMenu } from '../menus/menus'
import { registerCustomViews } from './customViews'
import { useViews } from './state'
import { canUseWindows, hideWindow, newWindow, viewsApi } from './windows'

async function sideBySide(): Promise<void> {
  const api = viewsApi()
  if (!api) return
  if (useViews.getState().pair) return api.compare(null)
  const others = (await api.list()).filter((w) => !w.current && !w.hidden)
  if (!others.length) return void useUi.getState().showMessage('View Side by Side', 'There is only one window. Open another workbook, or another window on this one with View > New Window.')
  if (others.length === 1) return api.compare(others[0].id)
  useUi.getState().openDialog({ type: 'compareWindows', windows: others })
}

async function unhide(): Promise<void> {
  const windows = (await viewsApi()?.list() ?? []).filter((w) => w.hidden)
  if (windows.length) useUi.getState().openDialog({ type: 'unhideWindow', windows })
}

/** The menu of Switch Windows. */
export async function switchMenu(at: { x: number; y: number }, anchor?: HTMLElement): Promise<void> {
  const list: WindowEntry[] = (await viewsApi()?.list() ?? []).filter((w) => !w.hidden)
  openMenu(at.x, at.y, list.map((w, i) => ({ label: `${i + 1}  ${w.title}`, checked: w.current, action: () => viewsApi()?.activate(w.id) })), anchor)
}

export function registerWindowActions(): void {
  registerCustomViews()
  const paired = () => canUseWindows() && !!useViews.getState().pair
  register([
    { id: 'view.newWindow', label: 'New Window', run: () => newWindow(), enabled: () => !!viewsApi() && !isDocumentLoading() },
    { id: 'view.arrangeAll', label: 'Arrange All…', run: () => useUi.getState().openDialog({ type: 'arrangeWindows' }), enabled: canUseWindows },
    { id: 'view.hideWindow', label: 'Hide', run: () => hideWindow(), enabled: () => !!viewsApi() },
    { id: 'view.unhideWindow', label: 'Unhide…', run: () => unhide(), enabled: () => canUseWindows() && useViews.getState().hidden > 0 },
    { id: 'view.sideBySide', label: 'View Side by Side', run: () => sideBySide(), enabled: canUseWindows },
    { id: 'view.syncScroll', label: 'Synchronous Scrolling', run: () => viewsApi()?.sync(!useViews.getState().pair?.sync), enabled: paired },
    { id: 'view.resetWindows', label: 'Reset Window Position', run: () => viewsApi()?.resetPosition(), enabled: paired },
    { id: 'view.nextWindow', label: 'Next Window', run: () => viewsApi()?.next(false), enabled: () => !!viewsApi(), shortcut: 'Ctrl+F6' },
    { id: 'view.prevWindow', label: 'Previous Window', run: () => viewsApi()?.next(true), enabled: () => !!viewsApi(), shortcut: 'Ctrl+Shift+F6' }
  ])
}
