/**
 * Re-colouring cells when the workbook theme changes. Pure.
 *
 * Cells here store resolved colours (#RRGGBB), not theme slots, so "uses a
 * theme colour" means "is exactly one of the colours the old theme produces
 * through Excel's colour picker and built-in styles" (a slot at one of the
 * picker's tints). Each such colour moves to the same slot and tint of the new
 * theme. A colour two different slots of the old theme both produce is
 * ambiguous and left alone, as are all other colours ("cell fills stay as
 * authored" for anything that is not a theme colour).
 */
import type { IStyleData } from '@univerjs/presets'
import { hexOf } from '../../io/xlsx/styles'
import { themeColorSet } from './catalog'

export type ColorMap = Map<string, string>

/** Old colour -> new colour for every theme colour that changes. */
export function themeColorMap(oldPalette: readonly string[], newPalette: readonly string[]): ColorMap {
  const before = themeColorSet(oldPalette)
  const after = themeColorSet(newPalette)
  const map: ColorMap = new Map()
  const ambiguous = new Set<string>()
  for (const [key, from] of before) {
    const to = after.get(key)!
    const known = map.get(from)
    if (ambiguous.has(from)) continue
    if (known !== undefined && known !== to) {
      ambiguous.add(from)
      map.delete(from)
      continue
    }
    map.set(from, to)
  }
  for (const [from, to] of [...map]) if (from === to) map.delete(from)
  return map
}

function swap(color: unknown, map: ColorMap): { rgb: string } | null {
  const rgb = (color as { rgb?: unknown } | null | undefined)?.rgb
  const hex = hexOf(typeof rgb === 'string' ? rgb : undefined)
  const next = hex ? map.get(hex) : undefined
  return next ? { ...(color as object), rgb: next } : null
}

/** The style with theme colours moved to the new theme, or null when nothing changes. */
export function recolorStyle(style: IStyleData | null | undefined, map: ColorMap): IStyleData | null {
  if (!style || !map.size) return null
  let changed = false
  const out: IStyleData = { ...style }
  const cl = swap(style.cl, map)
  if (cl) {
    out.cl = cl
    changed = true
  }
  const bg = swap(style.bg, map)
  if (bg) {
    out.bg = bg
    changed = true
  }
  if (style.bd) {
    const bd = { ...style.bd } as Record<string, { s?: number; cl?: { rgb?: string | null } } | null | undefined>
    for (const [side, edge] of Object.entries(bd)) {
      const next = swap(edge?.cl, map)
      if (edge && next) {
        bd[side] = { ...edge, cl: next }
        changed = true
      }
    }
    out.bd = bd as IStyleData['bd']
  }
  return changed ? out : null
}
