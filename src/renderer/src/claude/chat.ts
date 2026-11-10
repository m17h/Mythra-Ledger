import { create } from 'zustand'
import type { ClaudeEvent, HistoryMessage } from '@core/api/protocol'
import { ensureClaudeExecutor } from './executor'
export interface ToolCard { id: string; tool: string; args: Record<string, unknown>; result?: Record<string, unknown>; error?: string; done: boolean }
export interface ChatMessage extends HistoryMessage { thinking?: string; tools?: ToolCard[] }
interface ChatState { messages: ChatMessage[]; busy: boolean; sessionId: string; error: string; cost: number; inputTokens: number; outputTokens: number; append(message: ChatMessage): void; reset(messages?: ChatMessage[]): void }
export const useChat = create<ChatState>((set) => ({ messages: [], busy: false, sessionId: '', error: '', cost: 0, inputTokens: 0, outputTokens: 0,
  append: message => set(s => ({ messages: [...s.messages, message], error: '' })),
  reset: (messages = []) => set({ messages, busy: false, sessionId: '', error: '', cost: 0, inputTokens: 0, outputTokens: 0 })
}))
let started = false
function id(): string { return globalThis.crypto.randomUUID() }
function updateAssistant(fn: (m: ChatMessage) => ChatMessage): void {
  useChat.setState(s => {
    const messages = [...s.messages]
    const last = messages[messages.length - 1]
    if (last?.role === 'assistant') messages[messages.length - 1] = fn(last)
    else messages.push(fn({ id: id(), role: 'assistant', text: '' }))
    return { messages }
  })
}
export function ensureChatBridge(): void {
  ensureClaudeExecutor()
  if (started || !window.api?.claude?.onEvent) return
  started = true
  window.api.claude.onEvent((event: ClaudeEvent) => {
    switch (event.type) {
      case 'busy': useChat.setState(s => ({ busy: event.busy, ...(!event.busy ? { messages: s.messages.map(m => ({ ...m, tools: m.tools?.map(t => t.done ? t : { ...t, done: true, error: 'Tool ended without a result. Inspect the workbook before retrying.' }) })) } : {}) })); break
      case 'session': useChat.setState({ sessionId: event.id }); break
      case 'error': useChat.setState({ error: event.message, busy: false }); break
      case 'text': updateAssistant(m => ({ ...m, text: m.text + event.text })); break
      case 'assistant': updateAssistant(m => ({ ...m, text: m.text ? m.text + '\n\n' + event.text : event.text })); break
      case 'thinking': updateAssistant(m => ({ ...m, thinking: (m.thinking ?? '') + event.text })); break
      case 'tool_start': updateAssistant(m => ({ ...m, tools: [...(m.tools ?? []), { id: event.id, tool: event.tool, args: event.args, done: false }] })); break
      case 'tool_finish': useChat.setState(s => ({ messages: s.messages.map(m => ({ ...m, tools: m.tools?.map(t => t.id === event.id ? { ...t, result: event.result, error: event.error, done: true } : t) })) })); break
      case 'result': useChat.setState({ cost: event.cost, inputTokens: event.inputTokens, outputTokens: event.outputTokens }); break
    }
  })
}

if (typeof window !== 'undefined') ensureChatBridge()
