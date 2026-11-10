/** Explicitly invoked, ONE short live request. Never imported by app or ordinary tests.
 * Bundle with Vite (externalize SDK + zod), then execute generated .mjs with plain Node.
 */
import { query, createSdkMcpServer, tool, type SDKUserMessage } from '@anthropic-ai/claude-agent-sdk'
import { mkdtempSync, rmSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { Workbook } from '../../core/model/workbook'
import { executeTool, type ToolContext } from '../../core/api'
import { toolRegistry } from '../../core/api/schemas'
const wb = new Workbook(); const a = { row: 0, col: 0 }
const ctx: ToolContext = { wb, activeSheetId: wb.sheets[0].id, selection: { active: a, ranges: [{ start: a, end: a }] }, setActiveSheet() {}, setSelection() {}, replaceWorkbook() {} }
let writes = 0
const server = createSdkMcpServer({ name: 'cellar', tools: [tool('write_range', toolRegistry.write_range.description, toolRegistry.write_range.schema.shape, async args => {
  writes++; return { content: [{ type: 'text', text: JSON.stringify(executeTool(ctx, 'write_range', args)) }] }
})] })
let finish!: () => void
async function* input(): AsyncGenerator<SDKUserMessage> {
  yield { type: 'user', session_id: '', parent_tool_use_id: null, message: { role: 'user', content: 'Call cellar write_range once: range A1:B3, values [["Item","Amount"],["Tea",3],["Bread",5]]. Then say done. No other task.' } }
  await new Promise<void>(r => { finish = r })
}
const cwd = mkdtempSync(join(tmpdir(), 'cellar-sdk-smoke-'))
const abortController = new AbortController()
const timer = setTimeout(() => abortController.abort(), 90000)
const env: NodeJS.ProcessEnv = { ...process.env, CLAUDE_AGENT_SDK_CLIENT_APP: 'cellar-personal-development-smoke/0.1.0' }
// Explicit user request is to check the already logged-in personal CLI, not an API key.
delete env.ANTHROPIC_API_KEY
const q = query({ prompt: input(), options: { cwd, env, settingSources: [], tools: [], allowedTools: ['mcp__cellar__write_range'], mcpServers: { cellar: server }, permissionMode: 'default', canUseTool: async name => name === 'mcp__cellar__write_range' ? { behavior: 'allow' } : { behavior: 'deny', message: 'Only write_range is allowed.' }, systemPrompt: 'You are testing a spreadsheet MCP integration. Use the provided tool exactly once.', model: 'haiku', maxTurns: 3, maxBudgetUsd: .12, abortController, persistSession: false } })
try {
  for await (const m of q) {
    if (m.type === 'system' && m.subtype === 'init') console.log(JSON.stringify({ type: 'init', model: m.model, apiKeySource: m.apiKeySource }))
    if (m.type === 'result') {
      console.log(JSON.stringify({ type: 'result', subtype: m.subtype, isError: m.is_error, cost: m.total_cost_usd, writes, cells: wb.sheets[0].cells.size, grid: [[wb.sheets[0].getValue(0, 0), wb.sheets[0].getValue(0, 1)], [wb.sheets[0].getValue(1, 0), wb.sheets[0].getValue(1, 1)], [wb.sheets[0].getValue(2, 0), wb.sheets[0].getValue(2, 1)]], ...(m.subtype !== 'success' ? { errors: m.errors } : {}) }))
      if (m.is_error || writes !== 1 || wb.sheets[0].getValue(2, 1) !== 5) process.exitCode = 1
      finish?.(); break
    }
  }
} catch (e) { console.error(e instanceof Error ? e.message : String(e)); process.exitCode = 1 }
finally { clearTimeout(timer); finish?.(); q.close(); abortController.abort(); rmSync(cwd, { recursive: true, force: true }) }
