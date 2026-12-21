// Puts the Claude Agent SDK's native Claude Code package for BOTH CPU architectures of a platform
// into node_modules, so one release machine can build x64 and arm64 packages that each bundle the
// right binary (build/afterPack.cjs keeps only the matching one per build).
//   node scripts/release/fetch-claude-binaries.mjs [win32|darwin]   (default: this platform)
import { execFileSync } from 'node:child_process'
import { existsSync, mkdirSync, readFileSync, readdirSync, rmSync } from 'node:fs'
import { join } from 'node:path'

const platform = process.argv[2] ?? process.platform
const scope = join(import.meta.dirname, '..', '..', 'node_modules', '@anthropic-ai')
const sdk = JSON.parse(readFileSync(join(scope, 'claude-agent-sdk', 'package.json'), 'utf8'))
const npm = process.platform === 'win32' ? 'npm.cmd' : 'npm'

for (const arch of ['x64', 'arm64']) {
  const name = `claude-agent-sdk-${platform}-${arch}`
  const version = sdk.optionalDependencies?.[`@anthropic-ai/${name}`]
  if (!version) throw new Error(`The SDK has no optional package ${name}`)
  const dir = join(scope, name)
  const installed = existsSync(join(dir, 'package.json')) && JSON.parse(readFileSync(join(dir, 'package.json'), 'utf8')).version
  if (installed === version) { console.log(`${name}@${version}: present`); continue }
  rmSync(dir, { recursive: true, force: true }); mkdirSync(dir, { recursive: true })
  // Relative paths and cwd only: GNU tar (Git Bash) misreads "C:\..." as a remote host.
  execFileSync(npm, ['pack', `@anthropic-ai/${name}@${version}`, '--silent'], { cwd: dir, stdio: ['ignore', 'pipe', 'inherit'], shell: process.platform === 'win32' })
  const tgz = readdirSync(dir).find(f => f.endsWith('.tgz'))
  if (!tgz) throw new Error(`npm pack produced no tarball for ${name}`)
  execFileSync('tar', ['-xzf', tgz, '--strip-components=1'], { cwd: dir, stdio: 'inherit' })
  rmSync(join(dir, tgz))
  console.log(`${name}@${version}: fetched`)
}
