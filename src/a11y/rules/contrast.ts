/**
 * Hard-to-read text contrast (Excel: Warning). WCAG 2.1 AA: text needs a
 * contrast ratio of at least 4.5:1 with its background, large text (18 pt, or
 * 14 pt bold) at least 3:1.
 *
 * Colours come from the cell style (own, row and column styles): font colour
 * `cl.rgb` (default black) and fill `bg.rgb` (default white). Theme colours that
 * carry no RGB value and conditional-format fills are not looked at.
 * Cells with the same colours next to each other are reported as one range.
 * The app's own look (dark, Blackout, Paper) only changes how the page is drawn,
 * never the cells' stored colours, so it never adds or hides an issue here: the
 * check is about the workbook as Excel and other readers will show it.
 */
import { rangeName } from '../../io/a1'
import { contrastRatio, formatRatio, parseColor, requiredRatio, type RGB, suggestColor, toHex } from '../colors'
import type { A11yIssue } from '../model'
import { type A11ySnapshot, cellsToRanges, contextOf, isFilled } from './context'

const BLACK: RGB = [0, 0, 0]
const WHITE: RGB = [255, 255, 255]
const DEFAULT_SIZE = 11
const PER_SHEET = 100

export function contrastRule(snapshot: A11ySnapshot): A11yIssue[] {
  const ctx = contextOf(snapshot)
  const issues: A11yIssue[] = []
  for (const sheet of ctx.sheets) {
    // Failing cells grouped by their colours and size class.
    const groups = new Map<string, { fg: RGB; bg: RGB; ratio: number; needed: number; cells: Array<{ row: number; column: number }> }>()
    ctx.eachCell(sheet, (row, column, cell) => {
      if (!isFilled(cell)) return
      const style = ctx.style(sheet, row, column, cell)
      if (!style.cl && !style.bg) return
      const fg = parseColor(style.cl?.rgb) ?? BLACK
      const bg = parseColor(style.bg?.rgb) ?? WHITE
      const needed = requiredRatio(style.fs ?? DEFAULT_SIZE, style.bl === 1)
      const ratio = contrastRatio(fg, bg)
      if (ratio >= needed) return
      const key = `${toHex(fg)}|${toHex(bg)}|${needed}`
      const group = groups.get(key) ?? { fg, bg, ratio, needed, cells: [] }
      group.cells.push({ row, column })
      groups.set(key, group)
    })
    let count = 0
    for (const group of groups.values()) {
      const suggestion = suggestColor(group.fg, group.bg, group.needed)
      for (const range of cellsToRanges(group.cells)) {
        if (++count > PER_SHEET) break
        issues.push({
          id: `contrast:${sheet.id}:${rangeName(range)}:${toHex(group.fg)}:${toHex(group.bg)}`,
          rule: 'contrast',
          severity: 'warning',
          sheetId: sheet.id,
          range,
          target: rangeName(range),
          message: `Text ${toHex(group.fg)} on ${toHex(group.bg)} has a contrast of ${formatRatio(group.ratio)}; ${group.needed === 3 ? 'large' : 'normal'} text needs ${group.needed}:1.`,
          howToFix: suggestion
            ? `Use a darker or lighter font colour, or a different fill. ${toHex(suggestion)} is the nearest font colour that passes.`
            : 'Choose a font colour and fill with more difference in lightness.',
          fix: suggestion ? { kind: 'fontColor', color: toHex(suggestion) } : undefined,
        })
      }
    }
  }
  return issues
}
