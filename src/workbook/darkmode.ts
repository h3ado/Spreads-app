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
import { DOCS_NORMAL_EDITOR_UNIT_ID_KEY, type FUniver, type IDisposable, isInternalEditorID } from '@univerjs/presets'
import { accentScale, canvasDarkInput, effectiveAccent } from '../app/accent'
import { applyDocumentScheme, onColorSchemeChange, sheetColorScheme, themeVariant, type ThemeVariant } from '../app/theme'
import { ICanvasColorService, IRenderManagerService } from '@univerjs/engine-render'
import { getUiSettings, onUiSettings } from '../app/ui-settings'
import { getController as getChartController } from '../charts/current'

type Palette = Record<string, unknown>

/** The part of Univer's ThemeService this needs. */
export interface ThemeServiceLike {
  getCurrentTheme(): Palette
  setTheme(theme: Palette): void
  getColorFromTheme?(name: string): string
}

interface CanvasLike {
  getContext?(): { _canvasColorService?: unknown }
}

/** What of Univer's render unit (one per workbook and per editor) this touches. */
interface RenderUnitLike {
  unitId: string
  engine?: { canvasColorService?: unknown; getCanvas?(): CanvasLike }
  scene?: { getViewports?(): Array<{ _cacheCanvas?: CanvasLike | null }>; getLayers?(): Array<{ _cacheCanvas?: CanvasLike | null }> }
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

/**
 * Header fills of Univer's table styles that carry white text. The dark sheet flips the text to
 * black, and these mid-tones to darker ones it could not be read on: they stay as they are.
 */
const TABLE_HEADERS = new Set(['#6280F9', '#31C48D', '#AC94FA', '#F17EBB', '#F98080'])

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
  /**
   * Univer has one dark switch for its ribbon and for the grid: the grid's colours are flipped as
   * they are drawn (CanvasColorService.getRenderColor) whenever that switch is on. For a white
   * sheet under dark chrome the switch stays on, and the canvases that show cells, the grid's and
   * the editor's that opens over a cell, get a colour service that does not flip. The other small
   * editors (formula bar, comments, formula fields) sit in the dark chrome and keep Univer's.
   */
  let white = false
  const get = <T,>(token: unknown): T | null => {
    try {
      return (api as unknown as { _injector: { get(token: unknown): T } })._injector.get(token)
    } catch {
      return null
    }
  }
  const colours = get<{ getRenderColor(color: string): string; _resolvedThemeColors?: Map<string, string> }>(ICanvasColorService)
  const onSheet = { getRenderColor: (color: string) => (white ? colours!._resolvedThemeColors?.get(color) ?? color : TABLE_HEADERS.has(color) ? color : colours!.getRenderColor(color)) }
  const useOnSheet = ({ unitId, engine, scene }: RenderUnitLike) => {
    if (!colours || !engine || (isInternalEditorID(unitId) && unitId !== DOCS_NORMAL_EDITOR_UNIT_ID_KEY)) return
    // Canvases made from here on take the engine's; the main one and the viewports' and layers' caches exist already.
    engine.canvasColorService = onSheet
    for (const canvas of [engine.getCanvas?.(), ...[...(scene?.getViewports?.() ?? []), ...(scene?.getLayers?.() ?? [])].map((part) => part._cacheCanvas)]) {
      const context = canvas?.getContext?.()
      if (context) context._canvasColorService = onSheet
    }
  }
  const renders = get<{ created$?: { subscribe(next: (unit: RenderUnitLike) => void): { unsubscribe(): void } }; getRenderAll?(): Map<string, RenderUnitLike> }>(IRenderManagerService)
  renders?.getRenderAll?.().forEach(useOnSheet)
  const created = renders?.created$?.subscribe(useOnSheet)
  // The editor over a cell without a fill takes this surface in dark mode (EditorContainer in
  // sheets-ui, the only place that asks for it by name): white, like the cell under it.
  const EDITOR_SURFACE = 'gray.800'
  const themeColour = themes?.getColorFromTheme?.bind(themes)
  if (themes && themeColour) themes.getColorFromTheme = (name) => themeColour(white && name === EDITOR_SURFACE ? 'gray.0' : name)
  const whiteSheet = (on: boolean) => {
    if (on === white) return
    white = on
    // The grid's canvas is see-through where cells have no fill: app.css paints white behind it.
    document.documentElement.toggleAttribute('data-white-sheet', on)
  }
  /** A white sheet under dark chrome gets dark row and column headers, as in Excel. */
  let darkHeaders = false
  const headers = (dark: boolean) => {
    if (!dark && !darkHeaders) return
    darkHeaders = dark
    const style = dark ? { backgroundColor: '#2b2d30', fontColor: '#e3e5e8', borderColor: '#45484e' } : {} // empty, not undefined values: those would override Univer's own colours with nothing (black, no text)
    // The corner box above the row numbers is its own shape.
    try {
      const unitId = api.getActiveWorkbook()?.getId()
      const render = unitId ? (api as unknown as { _injector: { get(token: unknown): { getRenderUnitById(id: string): { components?: Map<string, { setProps(props: { fill: string }): void; makeDirty?(dirty: boolean): void }> } | null } } })._injector.get(IRenderManagerService).getRenderUnitById(unitId) : null
      const corner = render?.components?.get('__SpreadsheetLeftTopPlaceholder__')
      corner?.setProps({ fill: dark ? '#2b2d30' : '#f8f9fa' })
      corner?.makeDirty?.(true)
    } catch {
      // No grid drawn yet.
    }
    for (const sheet of api.getActiveWorkbook()?.getSheets() ?? []) {
      const s = sheet as unknown as { customizeColumnHeader?(cfg: unknown): void; customizeRowHeader?(cfg: unknown): void }
      s.customizeColumnHeader?.({ headerStyle: style })
      s.customizeRowHeader?.({ headerStyle: style })
    }
  }
  const apply = () => {
    const scheme = applyDocumentScheme()
    const variant = themeVariant()
    const accent = effectiveAccent(getUiSettings().accent, variant, scheme)
    // Excel's dark mode keeps the cells white: so does the plain Dark theme, unless Settings asks
    // for a dark sheet. Blackout, Stealth and Terminal are dark all the way through.
    const sheetDark = sheetColorScheme() === 'dark'
    const key = `${variant}|${accent}|${scheme}|${sheetDark}`
    try {
      // The scheme first, then the palette: Univer reads the selection colour when the palette
      // is set, with the scheme of that moment. The other way round, the selection kept the
      // previous scheme's shade (pale mint) after a switch.
      if (api.isDarkMode() !== (scheme === 'dark')) api.toggleDarkMode(scheme === 'dark')
      whiteSheet(scheme === 'dark' && !sheetDark)
      if (themes && base && key !== appliedKey) {
        themes.setTheme(variantPalette(base, variant, accent, sheetDark))
        appliedKey = key
      }
      headers(scheme === 'dark' && !sheetDark)
      // The headers' renderer may not exist yet right after a workbook is created.
      setTimeout(() => { try { headers(darkHeaders) } catch { /* torn down */ } }, 400)
    } catch {
      // A grid being torn down: nothing to switch.
    }
    getChartController()?.setTheme(sheetDark ? 'dark' : 'light')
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
  // The dark-sheet switch, and sheets added or opened later (their headers follow too).
  const offSettings = onUiSettings(apply)
  const events = [api.addEvent(api.Event.ActiveSheetChanged, () => headers(darkHeaders)), api.addEvent(api.Event.WorkbookCreated, apply)]
  return {
    dispose: () => {
      off()
      offSettings()
      created?.unsubscribe()
      if (themes && themeColour) themes.getColorFromTheme = themeColour
      events.forEach((e) => e.dispose())
      try {
        if (themes && base && appliedKey !== 'null|null') themes.setTheme(base)
      } catch {
        // Already disposed.
      }
    },
  }
}
