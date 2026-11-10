import { ipcRenderer, type IpcRendererEvent } from 'electron'
import type { ChatTurn, ClaudeEvent, ClaudeSettings, ClaudeStatus, HistoryMessage, SessionSummary, ToolRequest, ToolResponse } from '../core/api/protocol'
function subscribe<T>(channel: string, callback: (value: T) => void): () => void {
  const listener = (_event: IpcRendererEvent, value: T) => callback(value)
  ipcRenderer.on(channel, listener)
  return () => ipcRenderer.removeListener(channel, listener)
}
export const claudeApi = {
  openLink: (url: string): Promise<void> => ipcRenderer.invoke('claude:open-link', url),
  status: (): Promise<ClaudeStatus> => ipcRenderer.invoke('claude:status'),
  /** Opens a terminal running `claude auth login` (Anthropic's own sign-in flow). */
  login: (): Promise<void> => ipcRenderer.invoke('claude:login'),
  settings: (): Promise<ClaudeSettings> => ipcRenderer.invoke('claude:settings'),
  updateSettings: (settings: Partial<Omit<ClaudeSettings, 'hasApiKey'>> & { apiKey?: string }): Promise<ClaudeSettings> => ipcRenderer.invoke('claude:update-settings', settings),
  send: (turn: ChatTurn): Promise<void> => ipcRenderer.invoke('claude:send', turn),
  interrupt: (): Promise<void> => ipcRenderer.invoke('claude:interrupt'),
  newChat: (): Promise<void> => ipcRenderer.invoke('claude:new'),
  history: (): Promise<SessionSummary[]> => ipcRenderer.invoke('claude:history'),
  resume: (id: string): Promise<HistoryMessage[]> => ipcRenderer.invoke('claude:resume', id),
  onEvent: (callback: (event: ClaudeEvent) => void): (() => void) => subscribe('claude:event', callback),
  onToolRequest: (callback: (request: ToolRequest) => void): (() => void) => subscribe('claude:tool-request', callback),
  onToolCancel: (callback: (requestId: string) => void): (() => void) => subscribe('claude:tool-cancel', callback),
  respondToTool: (response: ToolResponse): void => ipcRenderer.send('claude:tool-response', response)
}
