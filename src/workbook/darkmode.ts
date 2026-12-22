/**
 * Applies the app's colour scheme (src/app/theme.ts) to everything that draws:
 * the page's CSS variables, Univer's own UI and grid chrome (its dark mode
 * keeps cell fill colours as authored), and the charts.
 *
 * Blackout and Paper also swap Univer's theme palette (ThemeService): Univer
 * writes the palette into CSS variables for its UI, and the grid canvas resolves
 * its colour tokens (gray.0 cell background, gray.50 headers, gray.200/900 for
 * gridlines, primary.* for the selection) through the same palette, so the
 * variants reach the grid too. In dark mode the canvas inverts those tokens,
 * which is why Blackout darkens the dark end of the scale while Paper tints the
 * light end. Cells with their own fill keep it.
 */
import type { FUniver, IDisposable } from '@univerjs/presets'
import { accentScale, canvasDarkInput, effectiveAccent } from '../app/accent'
import { applyDocumentScheme, onColorSchemeChange, themeVariant, type ThemeVariant } from '../app/theme'
import { getUiSettings } from '../app/ui-settings'
import { getController as getChartController } from '../charts/current'

type Palette = Record<string, unknown>

/** The part of Univer's ThemeService this needs. */
export interface ThemeServiceLike {
  getCurrentTheme(): Palette
  setTheme(theme: Palette): void
}

const BLACKOUT_GRAYS = { 600: '#2a2a2a', 700: '#1c1c1c', 800: '#0a0a0a', 900: '#000000', 1000: '#000000' }

const PAPER_GRAYS = {
  0: '#F4F1EA',
  50: '#EFEBE3',
  100: '#E7E2D8',
  200: '#DCD6CA',
  300: '#A9A397',
  400: '#7D786E',
  500: '#55524B',
  600: '#3A3833',
  700: '#2B2A26',
  800: '#22211E',
  900: '#1B1B1B',
  1000: '#000000',
}

const PAPER_PRIMARY = {
  50: '#ECEBE7',
  100: '#E2E0DB',
  200: '#D0CDC6',
  300: '#B5B1A9',
  400: '#7A776F',
  500: '#55524C',
  600: '#3A3833',
  700: '#2B2A26',
  800: '#22211E',
  900: '#1B1B1B',
}

/** Terminal: Blackout's black and neutral greys (white and grey text, quiet dark gridlines and headers). */
const TERMINAL_GRAYS = BLACKOUT_GRAYS

/** Terminal accents: orange (selection, buttons, links). */
const TERMINAL_PRIMARY = {
  50: '#2A1503', 100: '#3D1F05', 200: '#5C2E07', 300: '#8A4509', 400: '#C2620E', 500: '#F07A12',
  600: '#FF8C1A', 700: '#FF9E3D', 800: '#FFB366', 900: '#FFC88F',
}

const STEALTH_PRIMARY = {
  50: '#1a1a1a',
  100: '#222222',
  200: '#2e2e2e',
  300: '#3d3d3d',
  400: '#5a5a5a',
  500: '#707070',
  600: '#808080',
  700: '#8f8f8f',
  800: '#9e9e9e',
  900: '#adadad',
}

/**
 * Univer's palette for a variant and accent colour, built on the palette Univer started with.
 * A chosen accent replaces Univer's `primary` scale (selection, active tab, buttons), also on Paper.
 */
export function variantPalette(base: Palette, variant: ThemeVariant | null, accent: string | null = null, dark = false): Palette {
  let palette = base
  if (variant === 'blackout') palette = { ...base, gray: { ...(base.gray as object), ...BLACKOUT_GRAYS } }
  // Stealth: Blackout's black, with greyscale accents (the page is also drawn in greyscale, app.css).
  if (variant === 'stealth') palette = { ...base, gray: { ...(base.gray as object), ...BLACKOUT_GRAYS }, primary: { ...(base.primary as object), ...STEALTH_PRIMARY }, indigo: { ...(base.indigo as object), ...STEALTH_PRIMARY } }
  // Terminal: black, white and grey text, orange accents and an orange cell selection.
  if (variant === 'terminal') palette = { ...base, gray: { ...(base.gray as object), ...TERMINAL_GRAYS }, primary: { ...(base.primary as object), ...TERMINAL_PRIMARY }, indigo: { ...(base.indigo as object), ...TERMINAL_PRIMARY } }
  if (variant === 'paper') {
    // Greyscale accents: the selection, buttons and links turn ink-grey.
    palette = { ...base, gray: { ...(base.gray as object), ...PAPER_GRAYS }, primary: { ...(base.primary as object), ...PAPER_PRIMARY }, indigo: { ...(base.indigo as object), ...PAPER_PRIMARY } }
  }
  if (accent) {
    const scale = accentScale(accent)
    // The cell selection is drawn in primary.600, which the canvas flips in dark mode (a vivid
    // green came out pale mint): hand it the pre-flipped colour so the accent itself is drawn.
    if (dark) scale[600] = canvasDarkInput(accent)
    palette = { ...palette, primary: { ...(palette.primary as object), ...scale } }
  }
  return palette
}

export function installColorScheme(api: FUniver, themes?: ThemeServiceLike): IDisposable {
  const base = themes?.getCurrentTheme()
  let appliedKey = 'null|null'
  const apply = () => {
    const scheme = applyDocumentScheme()
    const variant = themeVariant()
    const accent = effectiveAccent(getUiSettings().accent, variant, scheme)
    const key = `${variant}|${accent}|${scheme}`
    try {
      // The scheme first, then the palette: Univer reads the selection colour when the palette
      // is set, with the scheme of that moment. The other way round, the selection kept the
      // previous scheme's shade (pale mint) after a switch.
      if (api.isDarkMode() !== (scheme === 'dark')) api.toggleDarkMode(scheme === 'dark')
      if (themes && base && key !== appliedKey) {
        themes.setTheme(variantPalette(base, variant, accent, scheme === 'dark'))
        appliedKey = key
      }
    } catch {
      // A grid being torn down: nothing to switch.
    }
    getChartController()?.setTheme(scheme)
    // The grid redraws on its next frame; ask for it so no half-switched frame stays on screen.
    requestAnimationFrame(() => {
      try {
        const sheet = api.getActiveWorkbook()?.getActiveSheet()
        // A selection rectangle keeps the colour it was made with: without this it showed the
        // other scheme's shade (a pale mint) until another cell was clicked. Selecting the same
        // range again rebuilds it in the new palette.
        const selected = sheet?.getActiveRange()
        // The selection is drawn from its own copy of the palette, taken when it was made: tell
        // Univer to take the palette again, or the rectangle keeps the old scheme's shade.
        ;(api.getActiveWorkbook() as unknown as { showSelection?: () => void } | null)?.showSelection?.()
        void selected
        ;(sheet as { refreshCanvas?: () => void } | undefined)?.refreshCanvas?.()
      } catch {
        // No sheet in view.
      }
    })
  }
  apply()
  const off = onColorSchemeChange(apply)
  return {
    dispose: () => {
      off()
      try {
        if (themes && base && appliedKey !== 'null|null') themes.setTheme(base)
      } catch {
        // Already disposed.
      }
    },
  }
}
