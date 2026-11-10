// Deliberately no Electron/Node/SDK imports: this is also a renderer contract.
export interface ClaudeSettings { model: string; allowWeb: boolean; allowLocalTools: boolean; cliPath: string; hasApiKey: boolean }
export interface ClaudeStatus { ready: boolean; auth: 'api-key' | 'claude-code' | 'missing' | 'unknown'; message: string; cliPath?: string; secureStorage: boolean }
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
export const CLAUDE_POLICY_NOTICE = 'Third-party apps should use an API key or supported cloud provider. A Claude subscription is not a guaranteed entitlement for Cellar. Cellar never reads or stores Claude login tokens. Confirm your use with Anthropic before relying on subscription access.'
