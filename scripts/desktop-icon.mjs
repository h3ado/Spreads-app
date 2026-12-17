// Makes release/icon.icns, the Mac app icon, with macOS's own iconutil: every size of the
// iconset (16 to 1024 px) is drawn by scripts/lib/icon-art.mjs in the macOS icon grid (an
// 824/1024 body with a soft shadow), so small sizes are drawn for their size rather than scaled
// down, and electron-builder never downloads its icon converter. Run by `npm run desktop:pack`.
import { execFileSync } from 'node:child_process'
import { mkdirSync, rmSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { png } from './lib/icon-art.mjs'

const set = join('release', 'icon.iconset')
rmSync(set, { recursive: true, force: true })
mkdirSync(set, { recursive: true })
for (const size of [16, 32, 128, 256, 512]) {
  for (const scale of [1, 2]) {
    const name = `icon_${size}x${size}${scale === 2 ? '@2x' : ''}.png`
    writeFileSync(join(set, name), png(size * scale, 'mac'))
  }
}
execFileSync('iconutil', ['-c', 'icns', set, '-o', join('release', 'icon.icns')])
rmSync(set, { recursive: true, force: true })
console.log('release/icon.icns')
