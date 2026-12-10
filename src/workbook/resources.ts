/**
 * Reading another feature's plugin resource for a loaded workbook (the xlsx
 * extras, for imported theme and protection), through the hook that saves it.
 */
import type { Injector } from '@univerjs/presets'
import { IResourceManagerService } from '@univerjs/presets'

export function readResource<T = unknown>(injector: Injector, unitId: string, name: string): T | null {
  const hook = injector.get(IResourceManagerService).getAllResourceHooks().find((candidate) => candidate.pluginName === name)
  if (!hook) return null
  try {
    const json = hook.toJson(unitId)
    return json ? (JSON.parse(json) as T) : null
  } catch {
    return null
  }
}

/** The palette of a theme part (theme1.xml), in theme-index order, or null. */
export function paletteOfThemeXml(xml: string | null | undefined): string[] | null {
  if (!xml || typeof DOMParser === 'undefined') return null
  const doc = new DOMParser().parseFromString(xml, 'application/xml')
  const scheme = doc.getElementsByTagNameNS('*', 'clrScheme')[0]
  if (!scheme) return null
  const get = (name: string) => {
    const el = [...scheme.children].find((c) => c.localName === name)
    const srgb = el && [...el.children].find((c) => c.localName === 'srgbClr')
    if (srgb) return srgb.getAttribute('val')
    const sys = el && [...el.children].find((c) => c.localName === 'sysClr')
    return sys ? sys.getAttribute('lastClr') ?? (sys.getAttribute('val') === 'window' ? 'FFFFFF' : '000000') : null
  }
  const order = ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink']
  const out = order.map(get)
  return out.every((hex) => hex && /^[0-9a-f]{6}$/i.test(hex)) ? (out as string[]).map((hex) => hex.toUpperCase()) : null
}

export function fontsOfThemeXml(xml: string | null | undefined): { major: string | null; minor: string | null } {
  if (!xml || typeof DOMParser === 'undefined') return { major: null, minor: null }
  const doc = new DOMParser().parseFromString(xml, 'application/xml')
  const latin = (name: string) => {
    const font = doc.getElementsByTagNameNS('*', name)[0]
    const el = font && [...font.children].find((c) => c.localName === 'latin')
    return el?.getAttribute('typeface') ?? null
  }
  return { major: latin('majorFont'), minor: latin('minorFont') }
}
