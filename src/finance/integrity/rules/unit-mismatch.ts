/**
 * `unit-mismatch`: thousands and millions mixed. Conservative; every finding says why.
 *
 *  1. Format against stated unit: a row whose block (or label, or sheet title) states a
 *     unit ("($000)", "£m", "in millions") while a number format in the row shows another
 *     scale (`#,##0,` = thousands, `#,##0,,` = millions, a "K"/"M" suffix).
 *  2. Magnitude: in one statement line, a typed number about 1,000× (or 1/1,000×) the
 *     line's other typed numbers, which agree with one another (within 10×; at least 3).
 *  3. The same line twice: two rows with the same label (on different sheets or blocks)
 *     whose values for the same periods differ by about 1,000× more (or less) than their
 *     stated units say they should.
 *  4. Formulas: one that adds or subtracts cells whose blocks state different units, or
 *     a plain link/sum from blocks of another stated unit with no conversion. Any `*` or
 *     `/` in the formula is taken as a conversion and the formula is left alone.
 */
import { columnLabel } from '../../../audit/formula/parse'
import { formatScale, isPercentFormat, normalise, type Scale, scaleName, statedScale } from '../text'
import { numeric, quote, type RuleContext, show } from '../context'
import { additiveTerms, treeOf } from '../refs'
import type { IntegrityCellRef } from '../types'

const near = (ratio: number, target: number, tolerance = 0.05) => Math.abs(ratio / target - 1) <= tolerance

/** A label without its unit and punctuation, for matching the same line elsewhere. */
const lineKey = (label: string) => normalise(label.replace(/\(.*?\)/g, ' ')).replace(/\s+/g, ' ').trim()

export function unitMismatch(ctx: RuleContext): void {
  const lines = new Map<string, Array<{ sheetId: string; row: number; scale: Scale | null; label: string }>>()

  for (const sheet of ctx.workbook.sheets) {
    const layout = ctx.layout(sheet.id)
    if (!layout) continue
    for (const info of layout.rows.values()) {
      if (!info.data.length) continue
      const stated = layout.scaleOf(info.row)

      // 1. number format against the stated unit
      if (stated) {
        for (const column of info.data) {
          const cell = sheet.cell(info.row, column)
          const { scale, suffix } = formatScale(cell?.fmt ?? null)
          const shown = scale !== 1 ? scale : suffix
          if (!shown || shown === stated.scale) continue
          const others = info.data.filter((c) => c !== column).map((c) => ({ sheetId: sheet.id, row: info.row, column: c }))
          ctx.add({
            rule: 'unit-mismatch',
            sheetId: sheet.id,
            row: info.row,
            column,
            cells: [...(stated.at ? [{ sheetId: sheet.id, ...stated.at }] : []), ...others.slice(0, 3)],
            message: `${quote(info.label)} is stated in ${scaleName(stated.scale)} (${quote(stated.text)}), but the number format of ${columnLabel(column)}${info.row + 1} (${cell!.fmt}) shows ${scaleName(shown)}.`,
          })
          break
        }
      }

      // 2. a typed number 1,000× off the rest of its line. Percentages are another unit: they are
      // compared only with percentages (a sensitivity table's 8.0% row heading beside share prices).
      const allTyped = info.data.flatMap((c) => {
        const cell = sheet.cell(info.row, c)
        const v = numeric(cell)
        return v !== null && v !== 0 && !cell!.f ? [{ column: c, v: Math.abs(v), percent: isPercentFormat(cell!.fmt) }] : []
      })
      const percents = allTyped.filter((t) => t.percent).length
      const typed = allTyped.filter((t) => t.percent === percents * 2 > allTyped.length)
      if (typed.length >= 4) {
        const sorted = typed.map((t) => t.v).sort((a, b) => a - b)
        const median = sorted[sorted.length >> 1]
        const odd = typed.filter((t) => t.v / median >= 300 || median / t.v >= 300)
        const rest = typed.filter((t) => !odd.includes(t))
        const steady = rest.length >= 3 && rest.every((t) => t.v / median < 10 && median / t.v < 10)
        if (steady && odd.length && odd.length <= rest.length / 2) {
          for (const t of odd) {
            const ratio = t.v / median
            if (!near(ratio, 1000, 0.7) && !near(ratio, 1e6, 0.7) && !near(1 / ratio, 1000, 0.7) && !near(1 / ratio, 1e6, 0.7)) continue
            ctx.add({
              rule: 'unit-mismatch',
              sheetId: sheet.id,
              row: info.row,
              column: t.column,
              cells: rest.slice(0, 3).map((r) => ({ sheetId: sheet.id, row: info.row, column: r.column })),
              message: `${show(numeric(sheet.cell(info.row, t.column))!)} is about ${ratio > 1 ? `${show(Math.round(ratio / 1000) * 1000)}× larger` : `${show(Math.round(1 / ratio / 1000) * 1000)}× smaller`} than the rest of ${quote(info.label)} (typically ${show(median)}): probably typed in ${ratio > 1 ? 'units or thousands' : 'thousands or millions'} where the line uses ${ratio > 1 ? 'a larger' : 'a smaller'} unit.`,
            })
          }
        }
      }

      if (info.label && lineKey(info.label).length >= 4) {
        const key = lineKey(info.label)
        let list = lines.get(key)
        if (!list) lines.set(key, (list = []))
        list.push({ sheetId: sheet.id, row: info.row, scale: stated?.scale ?? null, label: info.label })
      }
    }
  }

  // 4. formulas adding cells of different stated units
  const flagged = new Set<string>()
  const statesUnits = (layout: NonNullable<ReturnType<RuleContext['layout']>>) => !!layout.sheetScale || layout.blocks.some((b) => b.scale) || [...layout.rows.values()].some((r) => r.label && statedScale(r.label))
  const anyUnits = ctx.workbook.sheets.some((s) => {
    const layout = ctx.layout(s.id)
    return !!layout && statesUnits(layout)
  })
  for (const sheet of anyUnits ? ctx.workbook.sheets : []) {
    const layout = ctx.layout(sheet.id)
    if (!layout) continue
    const local = statesUnits(layout)
    for (const [row, column] of sheet.formulas) {
      const formula = sheet.cell(row, column)?.f
      // Cheap first: no units on this sheet and nothing read from another sheet means nothing to compare.
      if (!formula || (!local && !formula.includes('!')) || /[*/]/.test(formula.replace(/"[^"]*"/g, ''))) continue
      const tree = treeOf(formula)
      const terms = tree ? additiveTerms(tree) : null
      if (!terms?.length) continue
      const scales: Array<{ scale: Scale; cell: IntegrityCellRef; text: string }> = []
      let unknown = false
      for (const term of terms) {
        const area = ctx.area((term.node as { text: string }).text, sheet.id)
        if (!area) {
          unknown = true
          continue
        }
        const target = ctx.layout(area.sheetId)
        const stated = target?.scaleOf(area.startRow)
        if (!stated) {
          unknown = true
          continue
        }
        // A range spanning blocks of different units is its own problem: take its first row.
        scales.push({ scale: stated.scale, cell: { sheetId: area.sheetId, row: area.startRow, column: area.startColumn }, text: stated.text })
      }
      const distinct = [...new Set(scales.map((s) => s.scale))]
      const own = layout.scaleOf(row)
      if (distinct.length > 1) {
        const [first, second] = distinct.map((s) => scales.find((x) => x.scale === s)!)
        flagged.add(`${sheet.id}|${row}`)
        ctx.add({
          rule: 'unit-mismatch',
          sheetId: sheet.id,
          row,
          column,
          cells: [first.cell, second.cell],
          message: `Adds ${ctx.address(first.cell, sheet.id)} (${scaleName(first.scale)}, ${quote(first.text)}) to ${ctx.address(second.cell, sheet.id)} (${scaleName(second.scale)}, ${quote(second.text)}) without converting.`,
        })
      } else if (!unknown && own && distinct.length === 1 && distinct[0] !== own.scale && scales.some((s) => s.cell.sheetId !== sheet.id || ctx.layout(sheet.id)!.blockOf(s.cell.row) !== layout.blockOf(row))) {
        const from = scales[0]
        flagged.add(`${sheet.id}|${row}`)
        const factor = from.scale / own.scale
        ctx.add({
          rule: 'unit-mismatch',
          sheetId: sheet.id,
          row,
          column,
          cells: [from.cell],
          message: `Brings in ${ctx.address(from.cell, sheet.id)} (${scaleName(from.scale)}, ${quote(from.text)}) into a line stated in ${scaleName(own.scale)} (${quote(own.text)}) without ${factor > 1 ? `multiplying by ${show(factor)}` : `dividing by ${show(1 / factor)}`}.`,
        })
      }
    }
  }

  // 3. the same line on two sheets (or in two blocks), 1,000× apart
  for (const list of lines.values()) {
    if (list.length < 2 || list.length > 6) continue
    for (let i = 0; i < list.length; i++) {
      for (let j = i + 1; j < list.length; j++) {
        const a = list[i]
        const b = list[j]
        if (flagged.has(`${a.sheetId}|${a.row}`) || flagged.has(`${b.sheetId}|${b.row}`)) continue
        const ratio = lineRatio(ctx, a, b)
        if (ratio === null) continue
        // a's numbers over b's numbers should be b.scale / a.scale.
        const expected = a.scale && b.scale ? b.scale / a.scale : 1
        const off = ratio / expected
        if (!near(off, 1000) && !near(off, 1 / 1000)) continue
        const why = a.scale && b.scale
          ? `stated in ${scaleName(a.scale)} and ${scaleName(b.scale)}`
          : a.scale || b.scale ? `one stated in ${scaleName((a.scale ?? b.scale)!)}, the other with no unit` : 'neither states a unit'
        ctx.add({
          rule: 'unit-mismatch',
          sheetId: b.sheetId,
          row: b.row,
          column: ctx.layout(b.sheetId)!.rows.get(b.row)!.data[0],
          cells: [{ sheetId: a.sheetId, row: a.row, column: ctx.layout(a.sheetId)!.rows.get(a.row)!.data[0] }],
          message: `${quote(b.label)} here is about 1,000× ${off > 1 ? 'smaller' : 'larger'} than the same line at ${ctx.address({ sheetId: a.sheetId, row: a.row, column: ctx.layout(a.sheetId)!.rows.get(a.row)!.labelColumn }, b.sheetId)} (${why}): one of them is in the wrong unit.`,
        })
      }
    }
  }
}

/** Median ratio of two rows' values over the periods both have (matched by period header, else column). */
function lineRatio(ctx: RuleContext, a: { sheetId: string; row: number }, b: { sheetId: string; row: number }): number | null {
  const la = ctx.layout(a.sheetId)
  const lb = ctx.layout(b.sheetId)
  if (!la || !lb) return null
  const ia = la.rows.get(a.row)
  const ib = lb.rows.get(b.row)
  if (!ia || !ib) return null
  const keyed = (layout: typeof la, row: number, columns: number[]) => new Map(columns.map((c) => [layout.periodKey(row, c) ?? `#${c}`, c]))
  const ka = keyed(la, a.row, ia.data)
  const kb = keyed(lb, b.row, ib.data)
  const ratios: number[] = []
  for (const [key, ca] of ka) {
    const cb = kb.get(key)
    if (cb === undefined) continue
    const va = numeric(ctx.cell(a.sheetId, a.row, ca))
    const vb = numeric(ctx.cell(b.sheetId, b.row, cb))
    if (!va || !vb || Math.sign(va) !== Math.sign(vb)) continue
    ratios.push(va / vb)
  }
  if (ratios.length < 2) return null
  ratios.sort((x, y) => x - y)
  const median = ratios[ratios.length >> 1]
  // Every period must tell the same story.
  return ratios.every((r) => near(r / median, 1, 0.2)) ? median : null
}

