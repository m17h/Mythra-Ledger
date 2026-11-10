import { app } from 'electron'
import { createRequire } from 'node:module'
import { existsSync } from 'node:fs'
import { homedir } from 'node:os'
import { delimiter, isAbsolute, join } from 'node:path'
import { spawn, execFile } from 'node:child_process'
import type { Options } from '@anthropic-ai/claude-agent-sdk'
import { resolveSettings } from '@anthropic-ai/claude-agent-sdk'
import type { ClaudeSettings } from '../../core/api/protocol'
const require = createRequire(import.meta.url)
function unpack(path: string): string { const real = path.replace(/app\.asar([\\/])/, 'app.asar.unpacked$1'); return existsSync(real) ? real : path }

/** New SDK releases ship a native CLI in an optional per-platform package. Never spawn a .cmd via a shell. */
export function resolveCli(override = ''): string {
  if (override) {
    if (!isAbsolute(override) || !existsSync(override)) throw new Error('CLI override must be an existing absolute path to a native executable or cli.js file.')
    if (/\.(cmd|bat|ps1|sh)$/i.test(override)) throw new Error('Choose the native claude executable or cli.js, not a shell wrapper.')
    return unpack(override)
  }
  try {
    const name = `@anthropic-ai/claude-agent-sdk-${process.platform}-${process.arch}/${process.platform === 'win32' ? 'claude.exe' : 'claude'}`
    const path = unpack(require.resolve(name)); if (existsSync(path)) return path
  } catch { /* optional binary omitted: fall through to user's installation */ }
  const executable = process.platform === 'win32' ? 'claude.exe' : 'claude'
  const dirs = [...(process.env.PATH ?? process.env.Path ?? '').split(delimiter), join(homedir(), '.local', 'bin'), join(homedir(), '.claude', 'local'), '/opt/homebrew/bin', '/usr/local/bin']
  for (const dir of dirs) if (dir && existsSync(join(dir, executable))) return join(dir, executable)
  // Legacy npm CLI: works on either platform using Electron's embedded Node runtime.
  for (const dir of dirs) {
    for (const candidate of [join(dir, 'node_modules', '@anthropic-ai', 'claude-code', 'cli.js'), join(dir, '..', 'lib', 'node_modules', '@anthropic-ai', 'claude-code', 'cli.js')]) if (existsSync(candidate)) return candidate
  }
  throw new Error('Claude Code executable not found. Reinstall Cellar with optional dependencies, install Claude Code, or set an absolute CLI path in settings.')
}
export function cliOptions(path: string, apiKey?: string): Pick<Options, 'pathToClaudeCodeExecutable' | 'env' | 'spawnClaudeCodeProcess'> {
  const env: NodeJS.ProcessEnv = { ...process.env, CLAUDE_AGENT_SDK_CLIENT_APP: 'cellar/0.1.0' }
  if (apiKey) env.ANTHROPIC_API_KEY = apiKey
  return {
    pathToClaudeCodeExecutable: path, env,
    spawnClaudeCodeProcess: o => {
      const js = /\.[cm]?js$/i.test(path)
      // executable is a runtime NAME union, not an arbitrary process.execPath. Use the supported spawn hook.
      return spawn(js ? process.execPath : o.command, o.args, { cwd: o.cwd, env: js ? { ...o.env, ELECTRON_RUN_AS_NODE: '1' } : o.env, signal: o.signal, windowsHide: true, stdio: ['pipe', 'pipe', 'pipe'] })
    }
  }
}
export async function probeLogin(path: string): Promise<boolean | null> {
  const js = /\.[cm]?js$/i.test(path)
  return new Promise(resolve => {
    execFile(js ? process.execPath : path, [...(js ? [path] : []), 'auth', 'status', '--json'], { timeout: 10000, windowsHide: true, maxBuffer: 64 * 1024, env: js ? { ...process.env, ELECTRON_RUN_AS_NODE: '1' } : process.env }, (err, stdout) => {
      try { const result: unknown = JSON.parse(stdout); if (result && typeof result === 'object' && 'loggedIn' in result) return resolve(Boolean(result.loggedIn)) } catch { /* older CLI lacks auth status */ }
      resolve(err ? null : false)
    })
  })
}
export function sessionDirectory(): string { return join(app.getPath('userData'), 'claude-workspace') }
export async function withDefaultModel(settings: ClaudeSettings): Promise<ClaudeSettings> {
  if (settings.model) return settings
  // Read ONLY the model scalar; never load user hooks, permissions, plugins or env into the query.
  try { const resolved = await resolveSettings({ cwd: sessionDirectory(), settingSources: ['user'] }); return { ...settings, model: process.env.ANTHROPIC_MODEL || resolved.effective.model || '' } }
  catch { return settings }
}
