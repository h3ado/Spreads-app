/**
 * Dev-only gallery of the icon kit (http://localhost:5173/icons.html; icons.html is not a build
 * input, so none of this reaches the production bundle). Every icon at 16 and 32 px, at 1× and 2×,
 * on light, dark, blackout, paper and Stealth, with colours on and off.
 */
import { addArt } from './art'
import { ART_ASSISTANT } from './art-assistant'
import { hasLargeIcon, iconDom, iconKeys, loadAllArt } from './index'

interface Theme { label: string; theme: string; variant?: string; bg: string; text: string; filter?: string }
const THEMES: Theme[] = [
  { label: 'Light', theme: 'light', bg: '#fff', text: '#3c4048' },
  { label: 'Dark', theme: 'dark', bg: '#1e1f22', text: '#d0d3d8' },
  { label: 'Blackout', theme: 'dark', variant: 'blackout', bg: '#000', text: '#d0d0d0' },
  { label: 'Paper', theme: 'light', variant: 'paper', bg: '#f4f1ea', text: '#1b1b1b' },
  { label: 'Stealth', theme: 'dark', variant: 'stealth', bg: '#000', text: '#a6a6a6', filter: 'grayscale(1) brightness(.75)' },
]

const only = new URLSearchParams(location.search).get('only')?.split(',')
const style = document.createElement('style')
style.textContent = `
  body { margin: 0; font: 12px/1.3 system-ui, sans-serif; background: #888; }
  section { padding: 10px 14px 14px; }
  h2 { margin: 0 0 8px; font-size: 13px; font-weight: 600; }
  .grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(150px, 1fr)); gap: 6px 10px; }
  .cell { display: flex; align-items: center; gap: 8px; min-height: 36px; }
  .cell span { font-size: 10px; opacity: .75; overflow-wrap: anywhere; }
  .big { display: flex; flex-wrap: wrap; gap: 16px; margin-top: 10px; }
  .big div { display: flex; flex-direction: column; align-items: center; gap: 4px; font-size: 10px; }
`
document.head.append(style)

/** At 2× zoom (CSS zoom draws the vector at twice the pixels, like a 2× screen). */
const zoomed = (svg: SVGSVGElement) => {
  svg.style.zoom = '2'
  return svg
}

await loadAllArt()
// The Assistant panel's drawings travel with the panel's lazy chunk; the gallery adds them itself.
addArt(ART_ASSISTANT)
const keys = iconKeys().filter((k) => !only || only.includes(k))
for (const t of THEMES) {
  for (const colours of t.variant === 'stealth' ? [true] : [true, false]) {
    const section = document.createElement('section')
    section.dataset.theme = t.theme
    if (t.variant) section.dataset.variant = t.variant
    if (!colours) section.dataset.iconColors = 'off'
    section.style.cssText = `background:${t.bg};color:${t.text};--sa-bg:${t.bg};${t.filter ? `filter:${t.filter}` : ''}`
    const h = document.createElement('h2')
    h.textContent = `${t.label}${colours ? '' : ' — colours off'}`
    const grid = document.createElement('div')
    grid.className = 'grid'
    for (const key of keys) {
      const cell = document.createElement('div')
      cell.className = 'cell'
      cell.title = key
      cell.append(iconDom(key, 16)!, zoomed(iconDom(key, 16)!))
      const name = document.createElement('span')
      name.textContent = key
      cell.append(name)
      grid.append(cell)
    }
    const big = document.createElement('div')
    big.className = 'big'
    for (const key of keys.filter(hasLargeIcon)) {
      const item = document.createElement('div')
      item.append(iconDom(key, 32)!, zoomed(iconDom(key, 32)!), key)
      big.append(item)
    }
    section.append(h, grid, big)
    document.body.append(section)
  }
}
