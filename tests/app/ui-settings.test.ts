import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { AutoHideBar } from '../../src/app/auto-hide'
import { colorSchemeSetting, resolvedColorScheme, setColorSchemeSetting, setDarkMode, themeVariant } from '../../src/app/theme'
import { DEFAULT_UI_SETTINGS, getUiSettings, LEGACY_SCHEME_KEY, onUiSettings, parseUiSettings, resetUiSettings, setUiSettings, UI_SETTINGS_KEY } from '../../src/app/ui-settings'
import { variantPalette } from '../../src/workbook/darkmode'
import { menuConfigFor, menuConfigWith, ribbonTypeFor, sheetsUiConfig } from '../../src/workbook/ui-prefs'

/** A fresh localStorage for each test. */
function stubStorage(initial: Record<string, string> = {}) {
  const map = new Map(Object.entries(initial))
  vi.stubGlobal('localStorage', {
    getItem: (key: string) => map.get(key) ?? null,
    setItem: (key: string, value: string) => void map.set(key, value),
    removeItem: (key: string) => void map.delete(key),
  })
  return map
}

afterEach(() => vi.unstubAllGlobals())

describe('UI settings store', () => {
  beforeEach(() => void stubStorage())

  it('starts from the defaults: nothing changes for existing users', () => {
    expect(getUiSettings()).toEqual(DEFAULT_UI_SETTINGS)
    expect(getUiSettings().autoHideBar).toBe(false)
    expect(getUiSettings().theme).toBe('system')
  })

  it('keeps the colour scheme chosen before the store existed (spreadsheet.colorScheme)', () => {
    stubStorage({ [LEGACY_SCHEME_KEY]: 'dark' })
    expect(getUiSettings().theme).toBe('dark')
    // A scheme saved in the new key wins over the old one.
    stubStorage({ [LEGACY_SCHEME_KEY]: 'dark', [UI_SETTINGS_KEY]: JSON.stringify({ theme: 'paper' }) })
    expect(getUiSettings().theme).toBe('paper')
    // Junk in the old key is ignored.
    stubStorage({ [LEGACY_SCHEME_KEY]: 'neon' })
    expect(getUiSettings().theme).toBe('system')
  })

  it('stores everything under one key and keeps the old key in step for light/dark/system', () => {
    const map = stubStorage()
    setUiSettings({ autoHideBar: true, theme: 'light' })
    expect(JSON.parse(map.get(UI_SETTINGS_KEY)!)).toMatchObject({ autoHideBar: true, theme: 'light' })
    expect(map.get(LEGACY_SCHEME_KEY)).toBe('light')
    setUiSettings({ theme: 'blackout' })
    expect(map.get(LEGACY_SCHEME_KEY)).toBe('light')
    expect(getUiSettings().theme).toBe('blackout')
  })

  it('drops bad values and unknown keys', () => {
    // An older version's 'auto' (words in wide windows) is icons only now.
    expect(parseUiSettings('{"barLabels":"auto"}').barLabels).toBe('never')
    expect(parseUiSettings('{"barLabels":"always"}').barLabels).toBe('always')
    expect(parseUiSettings('{"autoHideBar":"yes","barLabels":"sometimes","extra":1,"formulaBar":false}')).toEqual({ ...DEFAULT_UI_SETTINGS, formulaBar: false })
    expect(parseUiSettings('not json')).toEqual(DEFAULT_UI_SETTINGS)
    expect(parseUiSettings('[1,2]')).toEqual(DEFAULT_UI_SETTINGS)
  })

  it('ribbon style: Excel by default; the old compactRibbon switch becomes Compact', () => {
    expect(DEFAULT_UI_SETTINGS.ribbonStyle).toBe('excel')
    expect(parseUiSettings('{}').ribbonStyle).toBe('excel')
    // Settings saved before the ribbon style existed.
    expect(parseUiSettings('{"compactRibbon":true}').ribbonStyle).toBe('compact')
    expect(parseUiSettings('{"compactRibbon":false}').ribbonStyle).toBe('excel')
    // The new key wins, bad values fall back (to the old switch, then the default).
    expect(parseUiSettings('{"compactRibbon":true,"ribbonStyle":"classic"}').ribbonStyle).toBe('classic')
    expect(parseUiSettings('{"compactRibbon":true,"ribbonStyle":"huge"}').ribbonStyle).toBe('compact')
    expect(parseUiSettings('{"ribbonStyle":42}').ribbonStyle).toBe('excel')
    // The old key is not kept once the settings are written again.
    expect(parseUiSettings('{"compactRibbon":true}')).not.toHaveProperty('compactRibbon')
  })

  it('migrates a stored compact ribbon and writes only the new key back', () => {
    const map = stubStorage({ [UI_SETTINGS_KEY]: JSON.stringify({ compactRibbon: true, statusBar: false }) })
    expect(getUiSettings()).toMatchObject({ ribbonStyle: 'compact', statusBar: false })
    setUiSettings({ formulaBar: false })
    const stored = JSON.parse(map.get(UI_SETTINGS_KEY)!)
    expect(stored).toMatchObject({ ribbonStyle: 'compact', statusBar: false, formulaBar: false })
    expect(stored).not.toHaveProperty('compactRibbon')
  })

  it('tells subscribers about real changes only, with the previous settings', () => {
    const heard: Array<[boolean, boolean]> = []
    const off = onUiSettings((next, previous) => heard.push([next.statusBar, previous.statusBar]))
    setUiSettings({ statusBar: false })
    setUiSettings({ statusBar: false })
    off()
    setUiSettings({ statusBar: true })
    expect(heard).toEqual([[false, true]])
  })

  it('returns one object while nothing changed (for useSyncExternalStore)', () => {
    const a = getUiSettings()
    expect(getUiSettings()).toBe(a)
    setUiSettings({ ribbonStyle: 'compact' })
    expect(getUiSettings()).not.toBe(a)
  })

  it('reset puts every setting back, the theme included', () => {
    setUiSettings({ theme: 'paper', autoHideBar: true, barLabels: 'never', aiButton: false, reduceMotion: true })
    let calls = 0
    const off = onUiSettings(() => calls++)
    resetUiSettings()
    off()
    expect(getUiSettings()).toEqual(DEFAULT_UI_SETTINGS)
    expect(calls).toBe(1)
  })
})

describe('theme resolution', () => {
  beforeEach(() => void stubStorage())

  it('Blackout is a dark scheme with a variant, Paper a light one', () => {
    expect(resolvedColorScheme('blackout')).toBe('dark')
    expect(themeVariant('blackout')).toBe('blackout')
    expect(resolvedColorScheme('paper')).toBe('light')
    expect(themeVariant('paper')).toBe('paper')
    for (const plain of ['light', 'dark'] as const) {
      expect(resolvedColorScheme(plain)).toBe(plain)
      expect(themeVariant(plain)).toBeNull()
    }
    expect(themeVariant('system')).toBeNull()
    // No matchMedia in Node: "system" falls back to light.
    expect(resolvedColorScheme('system')).toBe('light')
  })

  it('remembers the dark look and the light look used last, each on its own side', () => {
    expect(getUiSettings()).toMatchObject({ theme: 'system', darkTheme: 'dark', lightTheme: 'light' })
    setColorSchemeSetting('terminal')
    expect(getUiSettings()).toMatchObject({ darkTheme: 'terminal', lightTheme: 'light' })
    setColorSchemeSetting('paper')
    expect(getUiSettings()).toMatchObject({ theme: 'paper', darkTheme: 'terminal', lightTheme: 'paper' })
    // "system" is neither: both sides keep what they had.
    setColorSchemeSetting('system')
    expect(getUiSettings()).toMatchObject({ darkTheme: 'terminal', lightTheme: 'paper' })
    // Settings stored before the two existed, and values that are not looks of that side.
    stubStorage({ [UI_SETTINGS_KEY]: JSON.stringify({ theme: 'stealth' }) })
    expect(getUiSettings()).toMatchObject({ darkTheme: 'stealth', lightTheme: 'light' })
    stubStorage({ [UI_SETTINGS_KEY]: JSON.stringify({ theme: 'light', darkTheme: 'paper', lightTheme: 'terminal' }) })
    expect(getUiSettings()).toMatchObject({ darkTheme: 'dark', lightTheme: 'light' })
  })

  it('the Dark mode switch turns between the two remembered looks', () => {
    setColorSchemeSetting('terminal')
    setDarkMode(false)
    expect(colorSchemeSetting()).toBe('light')
    setDarkMode(true)
    expect(colorSchemeSetting()).toBe('terminal')
    setColorSchemeSetting('paper')
    setDarkMode(true)
    expect(colorSchemeSetting()).toBe('terminal')
    setDarkMode(false)
    expect(colorSchemeSetting()).toBe('paper')
    // From "system": an explicit choice of the side asked for.
    setColorSchemeSetting('system')
    setDarkMode(true)
    expect(colorSchemeSetting()).toBe('terminal')
  })

  it('the setting functions go through the store', () => {
    setColorSchemeSetting('blackout')
    expect(colorSchemeSetting()).toBe('blackout')
    expect(resolvedColorScheme()).toBe('dark')
    expect(themeVariant()).toBe('blackout')
  })

  it("Univer's palette: Blackout darkens the dark greys, Paper tints the light ones and greys the accents", () => {
    const base = { gray: { 0: '#FFFFFF', 200: '#E3E5EA', 900: '#1B1C1F' }, primary: { 600: '#2C53F1' }, indigo: { 600: '#2C53F1' }, red: { 500: '#F05252' } }
    expect(variantPalette(base, null)).toBe(base)
    const blackout = variantPalette(base, 'blackout') as typeof base
    expect(blackout.gray[900]).toBe('#000000')
    expect(blackout.gray[0]).toBe('#FFFFFF')
    expect(blackout.primary).toBe(base.primary)
    const paper = variantPalette(base, 'paper') as typeof base
    expect(paper.gray[0]).toBe('#F4F1EA')
    expect(paper.primary[600]).toBe('#3A3833')
    expect(paper.red).toBe(base.red)
    expect(base.gray[0]).toBe('#FFFFFF')
  })
})

describe('layout switches reach Univer', () => {
  it('formula bar and footer parts, merged over the current config', () => {
    const current = { formulaBar: true, footer: { addSheetButtonConfig: { show: true } }, other: 1 }
    expect(sheetsUiConfig(current, { formulaBar: false, sheetTabs: true, statusBar: false })).toEqual({
      other: 1,
      formulaBar: false,
      footer: { addSheetButtonConfig: { show: true }, sheetBar: true, statisticBar: false, menus: false, zoomSlider: false },
    })
    expect(sheetsUiConfig(undefined, { formulaBar: true, sheetTabs: false, statusBar: true }).footer).toEqual({ sheetBar: false, statisticBar: true, menus: true, zoomSlider: true })
  })
})

describe('auto-hide file bar', () => {
  beforeEach(() => vi.useFakeTimers())
  afterEach(() => vi.useRealTimers())

  const make = () => {
    const changes: boolean[] = []
    const bar = new AutoHideBar((visible) => changes.push(visible))
    return { bar, changes }
  }

  it('always shows while the setting is off', () => {
    const { bar } = make()
    bar.pointerAt(500, false)
    expect(bar.visible).toBe(true)
  })

  it('hides when turned on, shows at the top edge, hides 600 ms after the pointer leaves', () => {
    const { bar, changes } = make()
    bar.setEnabled(true)
    expect(bar.visible).toBe(false)
    bar.pointerAt(300, false)
    expect(bar.visible).toBe(false)
    bar.pointerAt(7, false)
    expect(bar.visible).toBe(false)
    bar.pointerAt(2, false)
    expect(bar.visible).toBe(true)
    // Over the bar it stays, however long.
    bar.pointerAt(20, true)
    vi.advanceTimersByTime(5000)
    expect(bar.visible).toBe(true)
    bar.pointerAt(300, false)
    vi.advanceTimersByTime(599)
    expect(bar.visible).toBe(true)
    // Coming back in time cancels the hide.
    bar.pointerAt(20, true)
    vi.advanceTimersByTime(1000)
    expect(bar.visible).toBe(true)
    bar.pointerAt(300, false)
    bar.pointerAt(310, false)
    vi.advanceTimersByTime(600)
    expect(bar.visible).toBe(false)
    expect(changes).toEqual([false, true, false])
  })

  it('a hidden bar under the pointer does not count (only the hot zone brings it in)', () => {
    const { bar } = make()
    bar.setEnabled(true)
    bar.pointerAt(20, true)
    expect(bar.visible).toBe(false)
  })

  it('stays while an element inside has keyboard focus or a menu is open', () => {
    const { bar } = make()
    bar.setEnabled(true)
    bar.setFocusWithin(true)
    expect(bar.visible).toBe(true)
    bar.setFocusWithin(false)
    expect(bar.visible).toBe(false)
    bar.pointerAt(0, false)
    bar.setPopupOpen(true)
    bar.pointerAt(400, false)
    vi.advanceTimersByTime(2000)
    expect(bar.visible).toBe(true)
    bar.setPopupOpen(false)
    expect(bar.visible).toBe(false)
  })

  it('the touch handle shows it until the next press outside', () => {
    const { bar } = make()
    bar.setEnabled(true)
    bar.tap()
    expect(bar.visible).toBe(true)
    vi.advanceTimersByTime(5000)
    expect(bar.visible).toBe(true)
    bar.pressOutside()
    expect(bar.visible).toBe(false)
  })

  it('leaving the window counts as moving away; turning the setting off shows the bar', () => {
    const { bar } = make()
    bar.setEnabled(true)
    bar.pointerAt(1, false)
    bar.pointerLeftWindow()
    vi.advanceTimersByTime(600)
    expect(bar.visible).toBe(false)
    bar.setEnabled(false)
    expect(bar.visible).toBe(true)
  })
})

describe('ribbon style in Univer', () => {
  it('maps each style to a Univer ribbon type', () => {
    expect(ribbonTypeFor('excel')).toBe('grid')
    expect(ribbonTypeFor('classic')).toBe('classic')
    expect(ribbonTypeFor('compact')).toBe('collapsed')
  })

  it('swaps the Excel menu overrides in and out, keeping anything else in the menu config', () => {
    const excel = menuConfigFor('excel')
    expect(Object.keys(excel).length).toBeGreaterThan(100)
    expect(menuConfigFor('classic')).toEqual({})
    const other = { 'some.item': { order: 3 } }
    const withExcel = menuConfigWith(other, 'excel')
    expect(withExcel).toMatchObject(other)
    expect(withExcel['sheet.menu.paste']).toEqual(excel['sheet.menu.paste'])
    expect(menuConfigWith(withExcel, 'classic')).toEqual(other)
    expect(menuConfigWith(undefined, 'compact')).toEqual({})
  })
})
