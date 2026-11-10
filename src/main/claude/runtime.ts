import { app } from 'electron'
import { createRequire } from 'node:module'
import { existsSync } from 'node:fs'
import { homedir } from 'node:os'
import { delimiter, isAbsolute, join } from 'node:path'
import { spawn, execFile } from 'node:child_process'
import type { Options } from '@anthropic-ai/claude-agent-sdk'
import { resolveSettings } from '@anthropic-ai/claude-agent-sdk'
import type { ClaudeSettings } from '../../core/api/protocol'

// NOTE: electron-vite already injects a `require` shim into ESM main bundles, so never name this `require`.
const nodeRequire = createRequire(import.meta.url)
function unpack(path: string): string { const real = path.replace(/app\.asar([\\/])/, 'app.asar.unpacked$1'); return existsSync(real) ? real : path }
const isJs = (path: string) => /\.[cm]?js$/i.test(path)

/**
 * Where the Claude Code executable came from.
 * - `custom`:    absolute path the user chose in settings
 * - `installed`: the user's own Claude Code install (PATH / standard install locations)
 * - `bundled`:   the unmodified native Claude Code binary that ships inside the Agent SDK package
 */
export type CliSource = 'custom' | 'installed' | 'bundled'
export interface ResolvedCli { path: string; source: CliSource }

function installedCli(): string | undefined {
  const executable = process.platform === 'win32' ? 'claude.exe' : 'claude'
  const dirs = [
    ...(process.env.PATH ?? process.env.Path ?? '').split(delimiter),
    join(homedir(), '.local', 'bin'), join(homedir(), '.claude', 'local'),
    ...(process.platform === 'darwin' ? ['/opt/homebrew/bin', '/usr/local/bin'] : []),
    ...(process.platform === 'win32' && process.env.LOCALAPPDATA ? [join(process.env.LOCALAPPDATA, 'Programs', 'claude')] : [])
  ]
  for (const dir of dirs) if (dir && existsSync(join(dir, executable))) return join(dir, executable)
  // Legacy npm-installed CLI (cli.js) — run with Electron's embedded Node runtime.
  for (const dir of dirs) {
    if (!dir) continue
    for (const candidate of [join(dir, 'node_modules', '@anthropic-ai', 'claude-code', 'cli.js'), join(dir, '..', 'lib', 'node_modules', '@anthropic-ai', 'claude-code', 'cli.js')]) if (existsSync(candidate)) return candidate
  }
  return undefined
}
function bundledCli(): string | undefined {
  try {
    const name = `@anthropic-ai/claude-agent-sdk-${process.platform}-${process.arch}/${process.platform === 'win32' ? 'claude.exe' : 'claude'}`
    const path = unpack(nodeRequire.resolve(name)); return existsSync(path) ? path : undefined
  } catch { return undefined }
}

/**
 * Prefer the user's own Claude Code installation so Cellar runs on the same install (and the same
 * sign-in) they already use in their terminal. Cellar never modifies the binary, never reads its
 * credential store, and never alters its authentication; it only launches it through the Agent SDK.
 */
export function findCli(override = ''): ResolvedCli {
  if (override) {
    if (!isAbsolute(override) || !existsSync(override)) throw new Error('CLI override must be an existing absolute path to the claude executable or cli.js.')
    if (/\.(cmd|bat|ps1|sh)$/i.test(override)) throw new Error('Choose the native claude executable or cli.js, not a shell wrapper.')
    return { path: unpack(override), source: 'custom' }
  }
  const installed = installedCli(); if (installed) return { path: installed, source: 'installed' }
  const bundled = bundledCli(); if (bundled) return { path: bundled, source: 'bundled' }
  throw new Error('Claude Code was not found. Install Claude Code (https://code.claude.com), or set the path to your claude executable in settings.')
}
export function resolveCli(override = ''): string { return findCli(override).path }

/**
 * Only adds an API key when the user explicitly configured their own key in Cellar. Otherwise the
 * environment is passed through untouched so Claude Code uses whatever sign-in the user set up.
 */
export function cliOptions(path: string, apiKey?: string): Pick<Options, 'pathToClaudeCodeExecutable' | 'env' | 'spawnClaudeCodeProcess'> {
  const env: NodeJS.ProcessEnv = { ...process.env, CLAUDE_AGENT_SDK_CLIENT_APP: `cellar/${app.getVersion()}` }
  if (apiKey) env.ANTHROPIC_API_KEY = apiKey
  return {
    pathToClaudeCodeExecutable: path, env,
    spawnClaudeCodeProcess: o => {
      const js = isJs(path)
      return spawn(js ? process.execPath : o.command, o.args, { cwd: o.cwd, env: js ? { ...o.env, ELECTRON_RUN_AS_NODE: '1' } : o.env, signal: o.signal, windowsHide: true, stdio: ['pipe', 'pipe', 'pipe'] })
    }
  }
}

export interface LoginState { loggedIn: boolean | null; method?: string }
/** Asks Claude Code itself (`claude auth status`) — Cellar never touches credential files or tokens. */
export async function probeLogin(path: string): Promise<LoginState> {
  const js = isJs(path)
  return new Promise(resolve => {
    execFile(js ? process.execPath : path, [...(js ? [path] : []), 'auth', 'status', '--json'], { timeout: 10000, windowsHide: true, maxBuffer: 64 * 1024, env: js ? { ...process.env, ELECTRON_RUN_AS_NODE: '1' } : process.env }, (err, stdout) => {
      try {
        const result: unknown = JSON.parse(stdout)
        if (result && typeof result === 'object' && 'loggedIn' in result) {
          const method = 'authMethod' in result && typeof result.authMethod === 'string' ? result.authMethod : undefined
          return resolve({ loggedIn: Boolean(result.loggedIn), method })
        }
      } catch { /* older CLI lacks auth status */ }
      resolve({ loggedIn: err ? null : false })
    })
  })
}

const shQuote = (s: string) => `'${s.replace(/'/g, `'\\''`)}'`
/**
 * Opens a real terminal window running `claude auth login`, so sign-in happens entirely inside
 * Claude Code and Anthropic's own browser flow. Cellar never sees the credentials.
 */
export function openLoginTerminal(path: string): void {
  const js = isJs(path)
  if (process.platform === 'win32') {
    // `start` opens a new console window. Paths are validated existing absolute paths (no quotes possible on Windows).
    const command = js ? `"${process.execPath}" "${path}" auth login` : `"${path}" auth login`
    const child = spawn('cmd.exe', ['/d', '/c', `start "Claude Code sign-in" ${command}`], { windowsVerbatimArguments: true, detached: true, stdio: 'ignore', env: js ? { ...process.env, ELECTRON_RUN_AS_NODE: '1' } : process.env })
    child.unref(); return
  }
  const shell = js ? `ELECTRON_RUN_AS_NODE=1 ${shQuote(process.execPath)} ${shQuote(path)} auth login` : `${shQuote(path)} auth login`
  if (process.platform === 'darwin') {
    const script = `tell application "Terminal"\nactivate\ndo script "${shell.replace(/\\/g, '\\\\').replace(/"/g, '\\"')}"\nend tell`
    spawn('osascript', ['-e', script], { detached: true, stdio: 'ignore' }).unref(); return
  }
  spawn('x-terminal-emulator', ['-e', 'sh', '-c', shell], { detached: true, stdio: 'ignore' }).on('error', () => { /* no terminal emulator available */ }).unref()
}

export function sessionDirectory(): string { return join(app.getPath('userData'), 'claude-workspace') }
export async function withDefaultModel(settings: ClaudeSettings): Promise<ClaudeSettings> {
  if (settings.model) return settings
  // Read ONLY the model scalar; never load user hooks, permissions, plugins or env into the query.
  try { const resolved = await resolveSettings({ cwd: sessionDirectory(), settingSources: ['user'] }); return { ...settings, model: process.env.ANTHROPIC_MODEL || resolved.effective.model || '' } }
  catch { return settings }
}
