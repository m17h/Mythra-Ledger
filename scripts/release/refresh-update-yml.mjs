// Recomputes sha512 and size for every file listed in an electron-builder update manifest
// (latest.yml / latest-mac.yml), e.g. after stapling a notarization ticket onto the DMGs.
//   node scripts/release/refresh-update-yml.mjs dist/latest-mac.yml
import { createHash } from 'node:crypto'
import { readFileSync, statSync, writeFileSync } from 'node:fs'
import { dirname, join } from 'node:path'

const file = process.argv[2]
const dir = dirname(file)
const lines = readFileSync(file, 'utf8').split('\n')
const sha512 = name => createHash('sha512').update(readFileSync(join(dir, name))).digest('base64')
let current, top
for (let i = 0; i < lines.length; i++) {
  const url = lines[i].match(/^\s+- url: (.+)$/)
  if (url) { current = url[1].trim(); continue }
  const path = lines[i].match(/^path: (.+)$/)
  if (path) { top = path[1].trim(); current = undefined; continue }
  const target = lines[i].startsWith(' ') ? current : top
  if (!target) continue
  if (/^\s*sha512: /.test(lines[i])) lines[i] = lines[i].replace(/sha512: .*/, `sha512: ${sha512(target)}`)
  else if (/^\s+size: /.test(lines[i])) lines[i] = lines[i].replace(/size: .*/, `size: ${statSync(join(dir, target)).size}`)
}
writeFileSync(file, lines.join('\n'))
console.log(`refreshed ${file}`)
