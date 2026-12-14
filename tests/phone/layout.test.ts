import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { DEFAULT_UI_SETTINGS, getUiSettings, parseUiSettings, setUiSettings, UI_SETTINGS_KEY } from '../../src/app/ui-settings'
import { decideLayout, measureLayout, PHONE_MAX_WIDTH } from '../../src/phone/layout'

describe('layout decision', () => {
  const widths = [320, 375, 390, 430, 640, 641, 768, 1024, 2200]
  it('Auto: phone only when narrow (≤ 640 px) AND the primary pointer is coarse', () => {
    for (const width of widths) {
      expect(decideLayout('auto', width, true), `auto ${width} coarse`).toBe(width <= PHONE_MAX_WIDTH ? 'phone' : 'desktop')
      expect(decideLayout('auto', width, false), `auto ${width} fine`).toBe('desktop')
    }
  })

  it('Desktop and Phone force the layout whatever the screen', () => {
    for (const width of widths) {
      for (const coarse of [true, false]) {
        expect(decideLayout('desktop', width, coarse)).toBe('desktop')
        expect(decideLayout('phone', width, coarse)).toBe('phone')
      }
    }
  })

  it('treats an unknown width (0, NaN) as not narrow', () => {
    expect(decideLayout('auto', 0, true)).toBe('desktop')
    expect(decideLayout('auto', Number.NaN, true)).toBe('desktop')
  })

  it('the boundary is exactly 640 CSS px', () => {
    expect(decideLayout('auto', 640, true)).toBe('phone')
    expect(decideLayout('auto', 640.5, true)).toBe('desktop')
  })
})

describe('measureLayout (media queries)', () => {
  afterEach(() => vi.unstubAllGlobals())

  function stubMedia(narrow: boolean, coarse: boolean) {
    vi.stubGlobal('window', {
      innerWidth: narrow ? 390 : 1400,
      matchMedia: (query: string) => ({
        matches: query.includes('max-width') ? narrow : query.includes('coarse') ? coarse : false,
        addEventListener: () => {},
        removeEventListener: () => {},
      }),
    })
  }

  it('reads the viewport and pointer from matchMedia', () => {
    stubMedia(true, true)
    expect(measureLayout('auto')).toBe('phone')
    stubMedia(true, false)
    expect(measureLayout('auto')).toBe('desktop')
    stubMedia(false, true)
    expect(measureLayout('auto')).toBe('desktop')
    stubMedia(false, false)
    expect(measureLayout('phone')).toBe('phone')
    stubMedia(true, true)
    expect(measureLayout('desktop')).toBe('desktop')
  })
})

describe('layout settings', () => {
  beforeEach(() => {
    const map = new Map<string, string>()
    vi.stubGlobal('localStorage', {
      getItem: (key: string) => map.get(key) ?? null,
      setItem: (key: string, value: string) => void map.set(key, value),
      removeItem: (key: string) => void map.delete(key),
    })
  })
  afterEach(() => vi.unstubAllGlobals())

  it('defaults to Auto and a 115 % phone zoom', () => {
    expect(DEFAULT_UI_SETTINGS.layout).toBe('auto')
    expect(DEFAULT_UI_SETTINGS.phoneZoom).toBe(115)
    expect(getUiSettings().layout).toBe('auto')
  })

  it('settings saved before the phone layout existed keep everything else and get Auto', () => {
    const old = JSON.stringify({ theme: 'dark', autoHideBar: true, ribbonStyle: 'classic', accent: '#ff0000' })
    const parsed = parseUiSettings(old)
    expect(parsed.layout).toBe('auto')
    expect(parsed.phoneZoom).toBe(115)
    expect(parsed.theme).toBe('dark')
    expect(parsed.autoHideBar).toBe(true)
    expect(parsed.ribbonStyle).toBe('classic')
    expect(parsed.accent).toBe('#ff0000')
    // Older still: the compact switch is still read alongside.
    expect(parseUiSettings(JSON.stringify({ compactRibbon: true })).layout).toBe('auto')
  })

  it('keeps a valid choice and replaces junk with the default', () => {
    expect(parseUiSettings(JSON.stringify({ layout: 'phone', phoneZoom: 125 }))).toMatchObject({ layout: 'phone', phoneZoom: 125 })
    expect(parseUiSettings(JSON.stringify({ layout: 'desktop' })).layout).toBe('desktop')
    expect(parseUiSettings(JSON.stringify({ layout: 'mobile', phoneZoom: 333 }))).toMatchObject({ layout: 'auto', phoneZoom: 115 })
    expect(parseUiSettings(JSON.stringify({ layout: 3, phoneZoom: '125' }))).toMatchObject({ layout: 'auto', phoneZoom: 115 })
    expect(parseUiSettings('{broken').layout).toBe('auto')
  })

  it('is stored per browser with the other UI settings', () => {
    setUiSettings({ layout: 'phone', phoneZoom: 125 })
    expect(JSON.parse(localStorage.getItem(UI_SETTINGS_KEY)!)).toMatchObject({ layout: 'phone', phoneZoom: 125 })
    expect(getUiSettings().layout).toBe('phone')
  })
})
