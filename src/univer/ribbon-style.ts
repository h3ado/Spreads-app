/**
 * The Excel ribbon's generated CSS: each group's caption ("Clipboard", "Font", …) and each
 * button's place in its group's three rows (src/univer/ribbon-layout.ts, ribbonCss), redrawn
 * when groups are added at run time (plugins).
 * Univer renders the groups, so these are CSS rather than elements of ours.
 */
import { onDynamicRibbonChange, ribbonCss, ribbonTabs } from './ribbon-layout'

const STYLE_ID = 'sa-ribbon-layout'

export function installRibbonLayoutCss(doc: Document | undefined = typeof document === 'undefined' ? undefined : document): () => void {
  if (!doc || doc.getElementById(STYLE_ID)) return () => {}
  const style = doc.createElement('style')
  style.id = STYLE_ID
  style.textContent = ribbonCss(ribbonTabs())
  doc.head.appendChild(style)
  const off = onDynamicRibbonChange(() => {
    style.textContent = ribbonCss(ribbonTabs())
  })
  return () => {
    off()
    style.remove()
  }
}
