// electron-builder afterPack hook (runs before code signing).
// The Claude Agent SDK ships its native Claude Code binary as one optional package per platform and
// CPU (@anthropic-ai/claude-agent-sdk-<platform>-<arch>). A release machine can hold several of them
// (scripts/release/fetch-claude-binaries.mjs), so keep exactly the one this build's arch runs and
// fail the build if it is missing: otherwise the app would ship without its bundled Claude Code.
const { existsSync, readdirSync, rmSync } = require('node:fs')
const { join } = require('node:path')

const ARCH = { 0: 'ia32', 1: 'x64', 2: 'armv7l', 3: 'arm64', 4: 'universal' }

exports.default = async function afterPack(context) {
  const platform = context.electronPlatformName
  const arch = ARCH[context.arch]
  const resources = platform === 'darwin'
    ? join(context.appOutDir, `${context.packager.appInfo.productFilename}.app`, 'Contents', 'Resources')
    : join(context.appOutDir, 'resources')
  const scope = join(resources, 'app.asar.unpacked', 'node_modules', '@anthropic-ai')
  const keep = `claude-agent-sdk-${platform}-${arch}`
  if (!existsSync(join(scope, keep))) {
    throw new Error(`${keep} is missing from the package. Run: node scripts/release/fetch-claude-binaries.mjs ${platform}`)
  }
  for (const name of readdirSync(scope)) {
    if (name.startsWith('claude-agent-sdk-') && name !== keep) rmSync(join(scope, name), { recursive: true, force: true })
  }
  console.log(`  • afterPack: kept ${keep} only`)
}
