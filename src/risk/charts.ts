/**
 * Report charts as chart specs (pure), and drawing them on a sheet at a given
 * cell (UI thread). Charts are ordinary chart drawings (src/charts), so they
 * stay live, are edited in the chart editor, saved, and exported to xlsx.
 *
 * The tornado needs no chart kind of its own: it is a clustered bar chart of
 * "change in the output at the input's low" and "…at its high" with the two
 * series fully overlapped (Excel's overlap 100), so the bars extend left and
 * right of the base value. That is also exactly how it is written to xlsx.
 */
import type { FUniver } from '@univerjs/presets'
import { chartAltText } from '../charts/alt-text'
import { CHART_COMPONENT_KEY } from '../charts/catalog'
import { type ChartSpec, createSpec } from '../charts/model'
import type { ReportChart } from './reports'

/** Default sizes of the grid's headers, as drawing transforms count them. */
const ROW_HEADER = 46
const COLUMN_HEADER = 20

export function reportChartSpec(chart: ReportChart, sheetId: string, id: string): ChartSpec {
  const base = createSpec({ id, type: chart.type, source: { sheetId, range: chart.range } })
  return {
    ...base,
    subtype: chart.subtype ?? base.subtype,
    title: chart.title,
    headers: true,
    categories: true,
    orientation: 'columns',
    legend: { ...base.legend, show: chart.legend ?? 'auto', position: 'bottom' },
    axes: {
      ...base.axes,
      x: { ...base.axes.x, title: chart.xTitle ?? '', reverse: chart.reverseCategories ?? false, format: chart.categoryFormat ?? null },
      y: { ...base.axes.y, title: chart.yTitle ?? '', format: chart.valueFormat ?? null, ...(chart.valueCrossesAt !== undefined ? { crossesAt: chart.valueCrossesAt } : {}) },
    },
    options: {
      ...base.options,
      ...(chart.gapWidth !== undefined ? { gapWidth: chart.gapWidth } : {}),
      ...(chart.overlap !== undefined ? { overlap: chart.overlap } : {}),
    },
  }
}

/** Draws report charts on a sheet. Each is its own undoable insert. Returns the chart ids. */
export function drawReportCharts(api: FUniver, unitId: string, sheetId: string, charts: ReportChart[]): string[] {
  const fSheet = api.getWorkbook(unitId)?.getSheetBySheetId(sheetId)
  if (!fSheet) return []
  const sheet = fSheet.getSheet()
  const left = (column: number) => {
    let x = ROW_HEADER
    for (let c = 0; c < column; c++) x += sheet.getColumnWidth(c)
    return x
  }
  const top = (row: number) => {
    let y = COLUMN_HEADER
    for (let r = 0; r < row; r++) y += sheet.getRowHeight(r)
    return y
  }
  const ids: string[] = []
  for (const chart of charts) {
    const id = `chart-${Date.now().toString(36)}${Math.random().toString(36).slice(2, 8)}`
    const x = left(chart.anchor.column) + 4
    const y = top(chart.anchor.row) + 4
    const added = fSheet.addFloatDomToPosition({
      componentKey: CHART_COMPONENT_KEY,
      initPosition: { startX: x, endX: x + (chart.width ?? 480), startY: y, endY: y + (chart.height ?? 288) },
      // Alt text for the accessibility checker (src/charts/alt-text.ts moves it onto the drawing).
      data: { spec: reportChartSpec(chart, sheetId, id), altText: chart.altText || chartAltText(chart.type, chart.title) } as never,
      allowTransform: true,
    }, id)
    if (added) ids.push(id)
  }
  return ids
}
