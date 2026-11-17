// Deliberately no Electron/Node/SDK imports: this is also a renderer contract.
export const CLAUDE_MODELS = [{ id: 'haiku', label: 'Haiku' }, { id: 'sonnet', label: 'Sonnet' }, { id: 'opus', label: 'Opus' }, { id: 'fable', label: 'Fable' }] as const
export type ClaudeModel = (typeof CLAUDE_MODELS)[number]['id']
export const DEFAULT_CLAUDE_MODEL: ClaudeModel = 'sonnet'
export const CLAUDE_EFFORTS = [{ id: 'low', label: 'Low' }, { id: 'medium', label: 'Medium' }, { id: 'high', label: 'High' }, { id: 'xhigh', label: 'Extra high' }, { id: 'max', label: 'Max' }] as const
export type ClaudeEffort = (typeof CLAUDE_EFFORTS)[number]['id']
export const DEFAULT_CLAUDE_EFFORT: ClaudeEffort = 'high'
export interface ClaudeSettings { model: ClaudeModel; effort: ClaudeEffort; allowWeb: boolean; allowLocalTools: boolean; cliPath: string; hasApiKey: boolean }
export interface ClaudeStatus { ready: boolean; auth: 'api-key' | 'claude-code' | 'missing' | 'unknown'; message: string; cliPath?: string; cliSource?: 'custom' | 'installed' | 'bundled'; authMethod?: string; secureStorage: boolean }
export interface ToolRequest { requestId: string; sessionId: string; tool: string; args: Record<string, unknown>; deadline: number }
export interface ToolResponse { requestId: string; result?: Record<string, unknown>; error?: string }
export interface ChatTurn { text: string; context: Record<string, unknown> }
export interface SessionSummary { id: string; title: string; updatedAt: number }
export interface HistoryMessage { id: string; role: 'user' | 'assistant'; text: string }
export type ClaudeEvent =
  | { type: 'text' | 'thinking'; text: string }
  | { type: 'assistant'; id: string; text: string }
  | { type: 'tool_start'; id: string; tool: string; args: Record<string, unknown> }
  | { type: 'tool_finish'; id: string; result?: Record<string, unknown>; error?: string }
  | { type: 'session'; id: string }
  | { type: 'busy'; busy: boolean }
  | { type: 'error'; message: string }
  | { type: 'result'; cost: number; inputTokens: number; outputTokens: number; durationMs: number }
export const CLAUDE_POLICY_URL = 'https://code.claude.com/docs/en/legal-and-compliance#authentication-and-credential-use'
export const CLAUDE_POLICY_NOTICE = 'Mythra Ledger runs your own, unmodified Claude Code through the Claude Agent SDK. You sign in inside Claude Code with your own Claude account or Anthropic API key; Mythra Ledger never sees, reads, or stores your Claude login. Subscription usage counts toward your plan’s normal limits and is governed by Anthropic’s terms.'
