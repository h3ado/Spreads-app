// Makes release/icon.icns from public/icons/icon-512.png with macOS's own sips and iconutil,
// so electron-builder does not download its icon converter. Run by `npm run desktop:pack`.
import { execFileSync } from 'node:child_process'
import { mkdirSync, rmSync } from 'node:fs'
import { join } from 'node:path'

const source = 'public/icons/icon-512.png'
const set = join('release', 'icon.iconset')
rmSync(set, { recursive: true, force: true })
mkdirSync(set, { recursive: true })
for (const size of [16, 32, 128, 256, 512]) {
  for (const scale of [1, 2]) {
    const px = Math.min(size * scale, 512)
    const name = `icon_${size}x${size}${scale === 2 ? '@2x' : ''}.png`
    execFileSync('sips', ['-z', String(px), String(px), source, '--out', join(set, name)], { stdio: 'ignore' })
  }
}
execFileSync('iconutil', ['-c', 'icns', set, '-o', join('release', 'icon.icns')])
rmSync(set, { recursive: true, force: true })
console.log('release/icon.icns')
