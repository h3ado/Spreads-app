/** Picks the option builder for a chart type. Every builder is a pure `(spec, table, env) => option`. */
import type { ChartTable } from '../data'
import type { ChartSpec, ChartType } from '../model'
import { buildBoxplot } from './boxplot'
import { buildCartesian } from './cartesian'
import { type ChartOption, DEFAULT_ENV, emptyOption, type Env } from './common'
import { buildFunnel } from './funnel'
import { buildGauge } from './gauge'
import { buildHeatmap } from './heatmap'
import { buildHierarchy } from './hierarchy'
import { buildHistogram } from './histogram'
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
}

export function buildOption(spec: ChartSpec, table: ChartTable, env: Env = DEFAULT_ENV): ChartOption {
  const builder = BUILDERS[spec.type]
  if (!builder) return emptyOption('This chart type is not supported.')
  return builder(spec, table, env)
}

export type { ChartOption, Env, SeriesOption } from './common'
export { DEFAULT_ENV, emptyOption } from './common'
