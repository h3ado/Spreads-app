/**
 * Filled map (Excel's "Map" chart): one value per country or US state, shaded
 * on a colour scale. Sequential (one hue, light to dark) for magnitudes;
 * diverging (blue and red around a grey midpoint) for values above and below a
 * centre. Regions with no value stay the plain surface grey.
 */
import type { ChartTable } from '../data'
import { formatValue } from '../format'
import type { ChartSpec } from '../model'
import { MAP_LABELS, type MapId, matchRegion } from '../maps/regions'
import {
  baseOption, type ChartOption, DEFAULT_ENV, emptyOption, type Env, frame, SEQUENTIAL, THEME, tooltipBase, tooltipRow,
  tooltipTitle, valueFormat, visibleSeries,
} from './common'

/** Diverging ramp: blue and red arms of equal steps around a neutral grey (dataviz reference pair). */
export function divergingRamp(): string[] {
  const mid = THEME.mode === 'dark' ? '#383838' : '#efefef'
  return ['#0f4a96', '#257de0', '#84b9f3', mid, '#f5a3a3', '#ec4647', '#a61e1f']
}

export interface MapPoint {
  label: string
  region: string | null
  value: number
}

/** The (label, region, value) rows of the first series; labels that match no region keep `region: null`. */
export function mapPoints(spec: ChartSpec, table: ChartTable, index: ReadonlyMap<string, string>): MapPoint[] {
  const source = visibleSeries(spec, table)[0]
  if (!source) return []
  const out: MapPoint[] = []
  table.categories.forEach((label, i) => {
    const value = source.values[i]
    if (value === null || value === undefined || !label) return
    out.push({ label, region: matchRegion(label, index), value })
  })
  return out
}

export function buildMap(spec: ChartSpec, table: ChartTable, env: Env = DEFAULT_ENV): ChartOption {
  const map = (spec.subtype === 'us' ? 'us' : 'world') as MapId
  const source = visibleSeries(spec, table)[0]
  if (!source || !table.hasCategories) return emptyOption('A map chart needs a column of country or state names (or codes) and a column of numbers.')
  if (env.mapError) return emptyOption(env.mapError)
  if (!env.regions) return emptyOption(`Loading the map of ${MAP_LABELS[map].toLowerCase()}…`)
  const points = mapPoints(spec, table, env.regions)
  const matched = points.filter((p) => p.region !== null)
  if (!matched.length) return emptyOption(`None of the labels match ${map === 'us' ? 'a US state' : 'a country'} name or code.`)
  const values = matched.map((p) => p.value)
  const format = valueFormat(spec, source)
  const diverging = spec.options.mapScale === 'diverging'
  let min = Math.min(...values)
  let max = Math.max(...values)
  if (diverging) {
    // Symmetric around the midpoint, so equal distances get equally strong colours.
    const mid = spec.options.mapMid ?? 0
    const reach = Math.max(Math.abs(max - mid), Math.abs(min - mid)) || 1
    min = mid - reach
    max = mid + reach
  } else if (min === max) max = min + 1
  const { title, box } = frame({ ...spec, title: spec.title ?? source.name }, table, [], false, env)

  return {
    ...baseOption(table),
    title,
    tooltip: {
      ...tooltipBase('item'),
      formatter: (item: { name: string; value: number; data?: { source?: string } }) => (Number.isFinite(item.value)
        ? tooltipTitle(item.data?.source ?? item.name) + tooltipRow(null, source.name, formatValue(item.value, format))
        : tooltipTitle(item.name)),
    },
    visualMap: {
      type: 'continuous',
      min,
      max,
      calculable: false,
      orient: 'horizontal',
      left: 'center',
      bottom: 6,
      itemWidth: 10,
      itemHeight: Math.min(180, Math.max(80, env.width / 3)),
      text: [formatValue(max, format), formatValue(min, format)],
      textGap: 6,
      textStyle: { color: THEME.inkSecondary, fontSize: 11, fontFamily: THEME.font },
      inRange: { color: diverging ? divergingRamp() : SEQUENTIAL.slice(0, 11) },
      seriesIndex: 0,
    },
    series: [{
      type: 'map',
      map,
      name: source.name,
      roam: false,
      top: box.top,
      bottom: 40,
      left: 12,
      right: 12,
      // Regions without data are a quiet surface grey with a hairline border.
      itemStyle: { areaColor: THEME.mode === 'dark' ? '#2a2a2a' : '#f2f2f2', borderColor: THEME.surface, borderWidth: 0.5 },
      emphasis: { label: { show: false }, itemStyle: { areaColor: undefined, borderColor: THEME.ink, borderWidth: 1 } },
      select: { disabled: true },
      label: { show: false },
      data: matched.map((p) => ({ name: p.region, value: p.value, source: p.label })),
      // Unmatched labels, for the editor and tests.
      unmatched: points.filter((p) => p.region === null).map((p) => p.label),
    }],
  }
}
