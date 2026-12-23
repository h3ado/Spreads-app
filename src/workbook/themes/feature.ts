/**
 * The workbook theme on the UI thread: which theme is active (the
 * SHEET_WORKBOOK_THEME_PLUGIN resource; none means the file's own theme or
 * Office 2013-2022), and switching theme as one undo step that also moves
 * every theme-coloured cell to the new colours.
 */
import type { Injector } from '@univerjs/presets'
import { EXTRAS_RESOURCE } from '../../io/xlsx/extras'
import { restyleCells, storedCells } from '../cells'
import { fontsOfThemeXml, paletteOfThemeXml, readResource } from '../resources'
import { ResourceStore, runAsOneStep } from '../store'
import { themeById, THEMES, type WorkbookTheme } from './catalog'
import { recolorStyle, themeColorMap } from './recolor'

/** Stored in files: never rename. Read by src/io/xlsx/theme.ts on export. */
export const THEME_RESOURCE = 'SHEET_WORKBOOK_THEME_PLUGIN'
export const SET_THEME_MUTATION = 'workbook.mutation.set-theme'

export interface ThemeState {
  version: 1
  theme: WorkbookTheme | null
}

function readTheme(raw: unknown): ThemeState {
  const theme = (raw as { theme?: Partial<WorkbookTheme> } | null)?.theme
  if (!theme || !Array.isArray(theme.palette) || theme.palette.length !== 12 || !theme.palette.every((hex) => typeof hex === 'string' && /^[0-9A-F]{6}$/i.test(hex))) return { version: 1, theme: null }
  return {
    version: 1,
    theme: {
      id: String(theme.id ?? 'custom'),
      name: String(theme.name ?? 'Custom'),
      palette: theme.palette.map((hex) => hex.toUpperCase()),
      majorFont: String(theme.majorFont ?? 'Calibri Light'),
      minorFont: String(theme.minorFont ?? 'Calibri'),
    },
  }
}

export class ThemeFeature {
  readonly store: ResourceStore<ThemeState>

  constructor(private readonly injector: Injector, private readonly workbookOf: (unitId: string) => import('@univerjs/presets').Workbook | null) {
    this.store = new ResourceStore<ThemeState>(injector, {
      name: THEME_RESOURCE,
      mutationId: SET_THEME_MUTATION,
      empty: () => ({ version: 1, theme: null }),
      read: readTheme,
      isEmpty: (state) => !state.theme,
    })
  }

  /** The theme in effect: chosen in the app, else the imported file's, else Office 2013-2022. */
  current(unitId: string): WorkbookTheme {
    const chosen = this.store.get(unitId).theme
    if (chosen) return chosen
    const xml = readResource<{ workbook?: { themeXml?: string } }>(this.injector, unitId, EXTRAS_RESOURCE)?.workbook?.themeXml
    const palette = paletteOfThemeXml(xml)
    if (palette) {
      const fonts = fontsOfThemeXml(xml)
      const known = THEMES.find((theme) => theme.palette.join() === palette.join())
      return { id: known?.id ?? 'file', name: known?.name ?? 'Theme from file', palette, majorFont: fonts.major ?? 'Calibri Light', minorFont: fonts.minor ?? 'Calibri' }
    }
    return themeById(null)
  }

  /**
   * Switches theme as one undoable step, re-colouring cells that use the old
   * theme's colours. Returns the number of cells re-coloured, or -1 when nothing changed.
   */
  apply(unitId: string, themeId: string): number {
    return this.applyTheme(unitId, themeById(themeId))
  }

  /** Page Layout › Colors: the colour set of another theme, keeping this workbook's theme fonts. */
  applyColors(unitId: string, themeId: string): number {
    const colors = themeById(themeId)
    const before = this.current(unitId)
    return this.applyTheme(unitId, { ...before, id: before.majorFont === colors.majorFont && before.minorFont === colors.minorFont ? colors.id : 'custom', name: before.majorFont === colors.majorFont && before.minorFont === colors.minorFont ? colors.name : 'Custom', palette: [...colors.palette] })
  }

  /** Page Layout › Fonts: a heading and body font pair, keeping this workbook's theme colours. */
  applyFonts(unitId: string, majorFont: string, minorFont: string): number {
    const before = this.current(unitId)
    const known = THEMES.find((theme) => theme.palette.join() === before.palette.join() && theme.majorFont === majorFont && theme.minorFont === minorFont)
    return this.applyTheme(unitId, { ...before, id: known?.id ?? 'custom', name: known?.name ?? 'Custom', majorFont, minorFont })
  }

  /** Applies a whole theme (a catalogue one, or a mix of one's colours and another's fonts). */
  applyTheme(unitId: string, next: WorkbookTheme): number {
    const before = this.current(unitId)
    if (before.palette.join() === next.palette.join() && before.majorFont === next.majorFont && before.minorFont === next.minorFont && (before.id === next.id || next.id === 'custom')) return -1
    const map = themeColorMap(before.palette, next.palette)
    const workbook = this.workbookOf(unitId)
    const steps: Array<{ redo: import('../store').Mutation[]; undo: import('../store').Mutation[] }> = []
    let count = 0
    if (workbook && map.size) {
      for (const sheet of workbook.getSheets()) {
        const result = restyleCells(workbook, sheet, storedCells(sheet), (style) => recolorStyle(style, map) ?? undefined)
        if (result.count) {
          steps.push(result)
          count += result.count
        }
      }
    }
    const { redo, undo } = this.store.mutations(unitId, { version: 1, theme: next })
    steps.push({ redo: [redo], undo: [undo] })
    runAsOneStep(this.injector, unitId, steps)
    return count
  }

  dispose(): void {
    this.store.dispose()
  }
}
