/**
 * Charts for templates built in code: a chart spec placed as a floating drawing on a sheet
 * (sheet-builder turns it into the SHEET_DRAWING_PLUGIN resource). Kept apart from
 * sheet-builder so the templates Home lists do not pull the chart model in. Pure.
 */
import { CHART_COMPONENT_KEY } from '../../charts/catalog'
import { type ChartSpec, createSpec } from '../../charts/model'
import { type Drawing, rangeOf } from './sheet-builder'

/**
 * A chart of `range` (A1, on the sheet `sheetId`), its top-left corner at the cell `at`.
 * `also` adds further ranges as Ctrl-selecting them would (a header row plus one row of a wide
 * table). `description` is the alt text the accessibility checker reads.
 */
export function chart(
  sheetId: string,
  id: string,
  type: ChartSpec['type'],
  range: string,
  title: string,
  place: { at: string; width?: number; height?: number },
  description: string,
  extra: Partial<Omit<ChartSpec, 'extraRanges'>> & { also?: string[] } = {},
): Drawing {
  const { also, ...rest } = extra
  const spec: ChartSpec = { ...createSpec({ id, type, source: { sheetId, range: rangeOf(range) } }), title, ...rest, extraRanges: (also ?? []).map(rangeOf) }
  return { id, componentKey: CHART_COMPONENT_KEY, data: { spec }, description, at: place.at, width: place.width ?? 520, height: place.height ?? 300 }
}
