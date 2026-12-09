/** Picks the option builder for a chart type. Every builder is a pure `(spec, table, env) => option`. */
import type { ChartTable } from '../data'
import type { ChartSpec, ChartType } from '../model'
import { buildBoxplot } from './boxplot'
import { buildCartesian } from './cartesian'
import { type ChartOption, DEFAULT_ENV, type Dict, emptyOption, type Env } from './common'
import { buildFunnel } from './funnel'
import { buildGauge } from './gauge'
import { buildHeatmap } from './heatmap'
import { buildHierarchy } from './hierarchy'
import { buildHistogram } from './histogram'
import { buildMap } from './map'
import { buildPie } from './pie'
import { buildRadar } from './radar'
import { buildScatter } from './scatter'
import { buildStock } from './stock'
import { buildWaterfall } from './waterfall'

type Builder = (spec: ChartSpec, table: ChartTable, env?: Env) => ChartOption

const BUILDERS: Record<ChartType, Builder> = {
  column: buildCartesian,
  bar: buildCartesian,
  line: buildCartesian,
  area: buildCartesian,
  combo: buildCartesian,
  pie: buildPie,
  scatter: buildScatter,
  bubble: buildScatter,
  radar: buildRadar,
  stock: buildStock,
  waterfall: buildWaterfall,
  funnel: buildFunnel,
  treemap: buildHierarchy,
  sunburst: buildHierarchy,
  histogram: buildHistogram,
  boxplot: buildBoxplot,
  heatmap: buildHeatmap,
  gauge: buildGauge,
  map: buildMap,
}

export function buildOption(spec: ChartSpec, table: ChartTable, env: Env = DEFAULT_ENV): ChartOption {
  const builder = BUILDERS[spec.type]
  if (!builder) return emptyOption('This chart type is not supported.')
  // A title linked to a cell shows that cell's text, whatever is typed in the title box.
  const resolved = spec.titleRef !== null && spec.titleRef !== undefined && env.linkedTitle !== undefined ? { ...spec, title: env.linkedTitle } : spec
  return decorate(resolved, builder(resolved, table, env), env)
}

/** Chart-area and plot-area fill and border (Excel's Format Chart Area / Plot Area). */
export function decorate(spec: ChartSpec, option: ChartOption, env: Env): ChartOption {
  const chart = spec.chartArea ?? { fill: null, border: null }
  const plot = spec.plotArea ?? { fill: null, border: null }
  if (!chart.fill && !chart.border && !plot.fill && !plot.border) return option
  const next: ChartOption = { ...option }
  if (chart.fill) next.backgroundColor = chart.fill
  if (chart.border) {
    const existing = Array.isArray(next.graphic) ? next.graphic : next.graphic ? [next.graphic] : []
    next.graphic = [...existing, {
      type: 'rect',
      silent: true,
      z: -1,
      shape: { x: 0.5, y: 0.5, width: env.width - 1, height: env.height - 1, r: 4 },
      style: { fill: 'none', stroke: chart.border, lineWidth: 1 },
    }]
  }
  if ((plot.fill || plot.border) && next.grid) {
    next.grid = { ...(next.grid as Dict), show: true, backgroundColor: plot.fill ?? 'transparent', borderColor: plot.border ?? 'transparent', borderWidth: plot.border ? 1 : 0 }
  }
  return next
}

export type { ChartOption, Env, SeriesOption } from './common'
export { DEFAULT_ENV, emptyOption, setChartTheme, THEME, type ChartTheme } from './common'
