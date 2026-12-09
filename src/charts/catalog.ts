/**
 * The list of chart types and their names. Kept apart from the rest of the
 * model because the insert menus need it at startup, and everything imported
 * by the menus lands in the initial bundle.
 */

/** Key of the float-DOM component every chart is drawn with. Stored in saved files: never rename. */
export const CHART_COMPONENT_KEY = 'sheet-chart'

export const CHART_TYPES = [
  'column', 'bar', 'line', 'area', 'pie', 'scatter', 'bubble', 'radar', 'stock',
  'waterfall', 'funnel', 'treemap', 'sunburst', 'histogram', 'boxplot', 'combo', 'heatmap', 'gauge', 'map',
] as const

export type ChartType = typeof CHART_TYPES[number]

/** Human-readable names, used by the editor and the insert menu. */
export const CHART_LABELS: Record<ChartType, string> = {
  column: 'Column',
  bar: 'Bar',
  line: 'Line',
  area: 'Area',
  pie: 'Pie',
  scatter: 'Scatter',
  bubble: 'Bubble',
  radar: 'Radar',
  stock: 'Stock',
  waterfall: 'Waterfall',
  funnel: 'Funnel',
  treemap: 'Treemap',
  sunburst: 'Sunburst',
  histogram: 'Histogram',
  boxplot: 'Box and whisker',
  combo: 'Combo',
  heatmap: 'Heatmap',
  gauge: 'Gauge',
  map: 'Map',
}
