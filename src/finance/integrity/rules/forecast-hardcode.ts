/**
 * `forecast-hardcode`: a typed number in a forecast column of a row whose other forecast
 * cells are formulas: it will not follow the model when the drivers change.
 *
 * Forecast columns come from the timeline over the row (its Forecast periods), else from
 * the period header above the row ("2026E", "FY27F", "Forecast", "Budget"). Without
 * either, a row counts as forecast from its first formula on when at least three
 * quarters of the cells from there are formulas (actuals are typed on the left).
 *
 * Guards: at least two formulas in the row's forecast cells and more formulas than
 * typed numbers; header rows and timeline header blocks are never line items.
 * Quick fix: the nearest formula in the row, filled into the cell.
 */
import { columnLabel } from '../../../audit/formula/parse'
import { numeric, quote, type RuleContext, show } from '../context'
import { shiftFormula } from '../refs'

/** Least formulas in a row's forecast cells before a typed number among them is reported. */
const MIN_FORMULAS = 2
/** Without forecast columns: least formulas, and their least share, from the first formula on. */
const INFERRED_MIN = 3
const INFERRED_SHARE = 0.75

export function forecastHardcode(ctx: RuleContext): void {
  for (const sheet of ctx.workbook.sheets) {
    const layout = ctx.layout(sheet.id)
    if (!layout) continue
    for (const info of layout.rows.values()) {
      if (info.data.length < 3 || layout.inTimelineHeader(info.row)) continue
      const known = layout.forecastColumns(info.row)
      let region: number[]
      let inferred = false
      if (known) {
        const set = new Set(known)
        region = info.data.filter((c) => set.has(c))
      } else {
        const firstFormula = info.data.findIndex((c) => !!sheet.cell(info.row, c)?.f)
        if (firstFormula < 0) continue
        region = info.data.slice(firstFormula)
        inferred = true
      }
      const formulas = region.filter((c) => !!sheet.cell(info.row, c)?.f)
      const typed = region.filter((c) => !sheet.cell(info.row, c)?.f && numeric(sheet.cell(info.row, c)) !== null)
      if (!typed.length || formulas.length < MIN_FORMULAS || formulas.length <= typed.length) continue
      if (inferred && (formulas.length < INFERRED_MIN || formulas.length / (formulas.length + typed.length) < INFERRED_SHARE)) continue
      for (const column of typed) {
        const nearest = [...formulas].sort((a, b) => Math.abs(a - column) - Math.abs(b - column) || a - b)[0]
        const source = sheet.cell(info.row, nearest)!.f!
        const fixed = shiftFormula(source, 0, column - nearest)
        const value = numeric(sheet.cell(info.row, column))!
        const period = layout.periodLabel(info.row, column)
        const where = known ? `forecast column ${columnLabel(column)}${period ? ` (${period})` : ''}` : `column ${columnLabel(column)}, among the row's forecast formulas`
        ctx.add({
          rule: 'forecast-hardcode',
          sheetId: sheet.id,
          row: info.row,
          column,
          cells: formulas.slice(0, 4).map((c) => ({ sheetId: sheet.id, row: info.row, column: c })),
          message: `${show(value)} is typed into ${where} of ${quote(info.label)}, where ${formulas.length} of the ${formulas.length + typed.length - 1} other forecast cells calculate (${columnLabel(nearest)}${info.row + 1}: ${source}); it will not follow the model.`,
          ...(fixed ? { fix: { label: `Use ${fixed}`, edits: [{ sheetId: sheet.id, row: info.row, column, value: fixed }] } } : {}),
        })
      }
    }
  }
}
