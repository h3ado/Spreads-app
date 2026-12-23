/**
 * The app's own look-and-feel preferences (Customise panel): colour scheme, file bar
 * behaviour, which parts of the grid's frame are shown, and a few feature switches.
 *
 * Kept per browser in localStorage under one key. These are personal preferences, not
 * workbook state: nothing here is saved in a file or sent to collaborators.
 *
 * The colour scheme used to live on its own under `spreadsheet.colorScheme`; that value
 * is still read when the new key holds no scheme, so existing users keep their choice.
 * (The Suggestions switch keeps its own key, src/suggest/settings.ts.)
 */
import { normaliseAccent } from './accent'
import { isLintRule, type LintRuleId } from '../lint/rules'

export type ColorSchemeSetting = 'system' | 'light' | 'dark' | 'blackout' | 'paper' | 'stealth' | 'terminal'
/** The dark looks and the light looks among the schemes ("system" is whichever the computer says). */
export type DarkScheme = 'dark' | 'blackout' | 'stealth' | 'terminal'
export type LightScheme = 'light' | 'paper'
export const DARK_SCHEMES: readonly DarkScheme[] = ['dark', 'blackout', 'stealth', 'terminal']
export const LIGHT_SCHEMES: readonly LightScheme[] = ['light', 'paper']
/** File bar words beside the icons: hidden in narrow windows (auto), always, or never. */
/** Words beside the title bar's icons. (A stored 'auto', an older choice, reads as the default: icons only.) */
export type BarLabels = 'always' | 'never'
/**
 * The ribbon's look: Excel (large buttons with the name under the icon, small ones in rows,
 * group captions; Univer's 'grid' ribbon), Classic (one row of icons under the tabs) or
 * Compact (one row, the tabs in a menu beside the buttons; Univer's 'collapsed').
 */
export type RibbonStyle = 'excel' | 'classic' | 'compact'
export const RIBBON_STYLES: readonly RibbonStyle[] = ['excel', 'classic', 'compact']
/**
 * Which layout the app uses: Auto picks the phone layout on narrow touch screens
 * (src/phone/layout.ts), Desktop and Phone force one (testing on a computer, tablets).
 */
export type LayoutSetting = 'auto' | 'desktop' | 'phone'
export const LAYOUT_SETTINGS: readonly LayoutSetting[] = ['auto', 'desktop', 'phone']
/** Grid zoom (per cent) the phone layout starts sheets at, for fingers rather than a pointer. */
export const PHONE_ZOOMS: readonly number[] = [100, 110, 115, 125, 150]

export interface UiSettings {
  theme: ColorSchemeSetting
  /**
   * The dark look and the light look used last. A Dark mode switch (Home) turns between these
   * two, so switching dark off and on again comes back to Terminal, not to plain Dark.
   * They follow `theme` by themselves (parseUiSettings); nothing sets them directly.
   */
  darkTheme: DarkScheme
  lightTheme: LightScheme
  /** Hide the file bar until the pointer reaches the top edge. */
  autoHideBar: boolean
  barLabels: BarLabels
  formulaBar: boolean
  sheetTabs: boolean
  statusBar: boolean
  /** Excel, Classic or Compact ribbon (replaces the old `compactRibbon` switch, still read). */
  ribbonStyle: RibbonStyle
  /** The AI assistant buttons on the Home tab. */
  aiButton: boolean
  /** No slides or fades in the app, whatever the system setting. */
  reduceMotion: boolean
  /** In the Dark theme, draw the sheet dark too. Off (the default) keeps the cells white, as Excel's dark mode does. */
  darkSheet: boolean
  /** Icons in colour families by meaning (bar-icons.tsx); off = the text colour. */
  iconColors: boolean
  /** Accent colour (#rrggbb) for buttons, links, selection and focus; null keeps the theme's own. */
  accent: string | null
  /** Auto (narrow touch screens get the phone layout), Desktop or Phone. */
  layout: LayoutSetting
  /** Zoom (per cent) sheets start at in the phone layout; one of PHONE_ZOOMS. */
  phoneZoom: number
  /** Check formulas while they are typed (src/lint): hints under the cell editor and formula bar. */
  formulaLint: boolean
  /** Lint rules switched off (a rule not listed is on). */
  lintRulesOff: readonly LintRuleId[]
  /** Typing next to an Excel table grows the table (src/tables/auto-expand.ts). */
  tableAutoExpand: boolean
}

export const UI_SETTINGS_KEY = 'spreadsheet.ui'
export const LEGACY_SCHEME_KEY = 'spreadsheet.colorScheme'

export const COLOR_SCHEMES: readonly ColorSchemeSetting[] = ['system', 'light', 'dark', 'blackout', 'paper', 'stealth', 'terminal']

export const DEFAULT_UI_SETTINGS: Readonly<UiSettings> = Object.freeze({
  theme: 'system',
  darkTheme: 'dark',
  lightTheme: 'light',
  autoHideBar: false,
  barLabels: 'never',
  formulaBar: true,
  sheetTabs: true,
  statusBar: true,
  ribbonStyle: 'excel',
  aiButton: true,
  reduceMotion: false,
  darkSheet: false,
  iconColors: true,
  accent: null,
  layout: 'auto',
  phoneZoom: 115,
  formulaLint: true,
  lintRulesOff: [],
  tableAutoExpand: true,
})

type Store = Pick<Storage, 'getItem' | 'setItem' | 'removeItem'>

/** Stand-in where the browser's storage is unavailable (private modes, tests): kept for the session. */
const memory = new Map<string, string>()
const memoryStorage: Store = {
  getItem: (key) => memory.get(key) ?? null,
  setItem: (key, value) => void memory.set(key, value),
  removeItem: (key) => void memory.delete(key),
}

function storage(): Store {
  try {
    return typeof localStorage === 'undefined' ? memoryStorage : localStorage
  } catch {
    return memoryStorage
  }
}

const isScheme = (value: unknown): value is ColorSchemeSetting => typeof value === 'string' && (COLOR_SCHEMES as readonly string[]).includes(value)
const isDark = (value: unknown): value is DarkScheme => typeof value === 'string' && (DARK_SCHEMES as readonly string[]).includes(value)
const isLight = (value: unknown): value is LightScheme => typeof value === 'string' && (LIGHT_SCHEMES as readonly string[]).includes(value)
const isLabels = (value: unknown): value is BarLabels => value === 'always' || value === 'never'
const isLayout = (value: unknown): value is LayoutSetting => typeof value === 'string' && (LAYOUT_SETTINGS as readonly string[]).includes(value)
const isPhoneZoom = (value: unknown): value is number => typeof value === 'number' && PHONE_ZOOMS.includes(value)
const isRibbonStyle = (value: unknown): value is RibbonStyle => typeof value === 'string' && (RIBBON_STYLES as readonly string[]).includes(value)

/** The stored ribbon style; settings written before it existed kept only `compactRibbon: true|false`. */
function ribbonStyleOf(stored: Record<string, unknown>): RibbonStyle {
  if (isRibbonStyle(stored.ribbonStyle)) return stored.ribbonStyle
  if (stored.compactRibbon === true) return 'compact'
  return DEFAULT_UI_SETTINGS.ribbonStyle
}

/** Reads stored JSON into a full settings object: unknown keys dropped, bad values replaced by defaults. */
export function parseUiSettings(raw: string | null, legacyScheme: string | null = null): UiSettings {
  let stored: Record<string, unknown> = {}
  try {
    const parsed = raw ? (JSON.parse(raw) as unknown) : null
    if (parsed && typeof parsed === 'object' && !Array.isArray(parsed)) stored = parsed as Record<string, unknown>
  } catch {
    // Damaged value: defaults.
  }
  const bool = (key: keyof UiSettings) => (typeof stored[key] === 'boolean' ? (stored[key] as boolean) : (DEFAULT_UI_SETTINGS[key] as boolean))
  const theme = isScheme(stored.theme) ? stored.theme : isScheme(legacyScheme) ? legacyScheme : DEFAULT_UI_SETTINGS.theme
  return {
    theme,
    // The look in use is the one remembered for its side; the other side keeps what it had.
    darkTheme: isDark(theme) ? theme : isDark(stored.darkTheme) ? stored.darkTheme : DEFAULT_UI_SETTINGS.darkTheme,
    lightTheme: isLight(theme) ? theme : isLight(stored.lightTheme) ? stored.lightTheme : DEFAULT_UI_SETTINGS.lightTheme,
    autoHideBar: bool('autoHideBar'),
    barLabels: isLabels(stored.barLabels) ? stored.barLabels : DEFAULT_UI_SETTINGS.barLabels,
    formulaBar: bool('formulaBar'),
    sheetTabs: bool('sheetTabs'),
    statusBar: bool('statusBar'),
    ribbonStyle: ribbonStyleOf(stored),
    aiButton: bool('aiButton'),
    reduceMotion: bool('reduceMotion'),
    darkSheet: bool('darkSheet'),
    iconColors: bool('iconColors'),
    accent: normaliseAccent(stored.accent),
    // Settings saved before the phone layout existed have neither: Auto, and the default zoom.
    layout: isLayout(stored.layout) ? stored.layout : DEFAULT_UI_SETTINGS.layout,
    phoneZoom: isPhoneZoom(stored.phoneZoom) ? stored.phoneZoom : DEFAULT_UI_SETTINGS.phoneZoom,
    formulaLint: bool('formulaLint'),
    lintRulesOff: Array.isArray(stored.lintRulesOff) ? [...new Set(stored.lintRulesOff.filter(isLintRule))] : [],
    tableAutoExpand: bool('tableAutoExpand'),
  }
}

type Listener = (next: UiSettings, previous: UiSettings) => void
const listeners = new Set<Listener>()
// The parsed settings for the raw strings last read, so unchanged settings keep one object (React's useSyncExternalStore).
let cache: { raw: string | null; legacy: string | null; value: UiSettings } | null = null

export function getUiSettings(): UiSettings {
  const store = storage()
  const raw = store.getItem(UI_SETTINGS_KEY)
  const legacy = store.getItem(LEGACY_SCHEME_KEY)
  if (cache && cache.raw === raw && cache.legacy === legacy) return cache.value
  const value = Object.freeze(parseUiSettings(raw, legacy)) as UiSettings
  cache = { raw, legacy, value }
  return value
}

function write(next: UiSettings): void {
  const previous = getUiSettings()
  const store = storage()
  store.setItem(UI_SETTINGS_KEY, JSON.stringify(next))
  // Older builds of the app read the scheme from its own key; keep it in step where they understand the value.
  if (next.theme === 'system' || next.theme === 'light' || next.theme === 'dark') store.setItem(LEGACY_SCHEME_KEY, next.theme)
  const current = getUiSettings()
  if (JSON.stringify(previous) === JSON.stringify(current)) return
  for (const listener of [...listeners]) listener(current, previous)
}

/** Changes some settings; listeners hear about it only if something actually changed. */
export function setUiSettings(patch: Partial<UiSettings>): UiSettings {
  write(parseUiSettings(JSON.stringify({ ...getUiSettings(), ...patch })))
  return getUiSettings()
}

/** Puts every setting back to its default (the colour scheme included). */
export function resetUiSettings(): void {
  write({ ...DEFAULT_UI_SETTINGS })
}

/** Called after any change, with the settings before it. Returns the unsubscribe function. */
export function onUiSettings(listener: Listener): () => void {
  listeners.add(listener)
  return () => {
    listeners.delete(listener)
  }
}

/** For useSyncExternalStore: subscribe without arguments to the listener. */
export const subscribeUiSettings = (onChange: () => void): (() => void) => onUiSettings(() => onChange())

// ------------------------------------------------------------- opening the Customise panel

const openers = new Set<() => void>()

/** Opens the Customise panel (from the ribbon, the command palette or the file bar). */
export function openCustomise(): void {
  for (const open of [...openers]) open()
}

/** The app shell registers how to open the panel. */
export function onOpenCustomise(open: () => void): () => void {
  openers.add(open)
  return () => {
    openers.delete(open)
  }
}
