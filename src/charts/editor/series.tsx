/**
 * The Series tab: everything Excel sets per series and per point (Format Data
 * Series / Format Data Point): data labels, marker, line, trendline, error
 * bars, stack group, invert if negative, legend entry, and per-point colour or
 * slice explosion. A point can be picked by clicking it in the chart.
 */
import { useEffect, useState, useSyncExternalStore } from 'react'
import {
  type ChartSpec, defaultErrorBars, defaultLabel, defaultTrendline, type ErrorBarSpec, type LabelPosition, type LabelSpec,
  type LineDash, type MarkerSymbol, type SeriesOverride, type TrendlineSpec,
} from '../model'
import { pieSlices } from '../options/pie'
import { seriesColor, seriesName } from '../options/common'
import { ERROR_BAR_LABELS, type ErrorBarType, TREND_LABELS, type TrendType } from '../trend'
import { Checkbox, ColorField, NUMBER_FORMATS, NumberField, Section, Select, TextField } from './fields'
import type { PanelProps } from './panels'

const CARTESIAN = new Set(['column', 'bar', 'line', 'area', 'combo'])

function withSeries(index: number, change: Partial<SeriesOverride>) {
  return (spec: ChartSpec): ChartSpec => {
    const next: SeriesOverride = { ...spec.series[String(index)], ...change }
    for (const key of Object.keys(next) as Array<keyof SeriesOverride>) {
      if (next[key] === undefined) delete next[key]
    }
    const series = { ...spec.series }
    if (Object.keys(next).length) series[String(index)] = next
    else delete series[String(index)]
    return { ...spec, series }
  }
}

const POSITIONS: ReadonlyArray<{ value: LabelPosition; label: string }> = [
  { value: 'auto', label: 'Automatic' }, { value: 'center', label: 'Center' }, { value: 'insideEnd', label: 'Inside end' },
  { value: 'insideBase', label: 'Inside base' }, { value: 'outsideEnd', label: 'Outside end' }, { value: 'above', label: 'Above' },
  { value: 'below', label: 'Below' }, { value: 'left', label: 'Left' }, { value: 'right', label: 'Right' },
]

export function SeriesPanel({ controller, chart, table, update }: PanelProps) {
  const { spec } = chart
  const picked = useSyncExternalStore(controller.subscribeState, () => controller.getPickedPoint())
  const [index, setIndex] = useState(table.series[0]?.index ?? 0)
  const [point, setPoint] = useState<number | null>(null)

  // A click on a mark in the chart selects its series and point here.
  useEffect(() => {
    if (!picked || picked.chartId !== chart.id) return
    const series = table.series.find((s) => seriesName(spec, s) === picked.seriesName) ?? (spec.type === 'pie' ? table.series[0] : undefined)
    if (series) setIndex(series.index)
    if (spec.type === 'pie') {
      const slice = pieSlices(spec, table)[picked.dataIndex]
      setPoint(slice && slice.index >= 0 ? slice.index : null)
    } else setPoint(picked.dataIndex)
  }, [picked]) // eslint-disable-line react-hooks/exhaustive-deps

  if (!table.series.length) return <p className="sc-editor__note">No series in this chart.</p>
  const series = table.series.find((s) => s.index === index) ?? table.series[0]
  const override = spec.series[String(series.index)] ?? {}
  const set = (change: Partial<SeriesOverride>) => update(withSeries(series.index, change))
  const cartesian = CARTESIAN.has(spec.type)
  const xy = spec.type === 'scatter' || spec.type === 'bubble'
  const pie = spec.type === 'pie'
  const lines = spec.type === 'line' || spec.type === 'area' || spec.type === 'combo' || (spec.type === 'scatter')
  const stacked = spec.subtype === 'stacked' || spec.subtype === 'percent'
  const label: LabelSpec = override.label ?? defaultLabel()
  const labelsOn = override.labels ?? spec.dataLabels
  const setLabel = (change: Partial<LabelSpec>) => set({ label: { ...label, ...change }, labels: true })
  const pointCount = series.values.length
  const pointNames = table.categories

  return (
    <>
      <Section title="Series">
        <Select
          label="Series"
          value={String(series.index)}
          options={table.series.map((s) => ({ value: String(s.index), label: seriesName(spec, s) }))}
          onChange={(value) => {
            setIndex(Number(value))
            setPoint(null)
          }}
        />
        <p className="sc-editor__note">Tip: click a bar, point or slice in the chart to pick it here.</p>
        <Checkbox label="Show in legend" checked={!override.legendHidden} onChange={(show) => set({ legendHidden: show ? undefined : true })} />
      </Section>

      <Section title="Data labels">
        <Checkbox label="Show labels for this series" checked={labelsOn} onChange={(on) => set({ labels: on })} />
        {labelsOn && (
          <>
            <div className="sc-checklist">
              <Checkbox label="Value" checked={label.value} onChange={(value) => setLabel({ value })} />
              <Checkbox label="Category name" checked={label.category} onChange={(category) => setLabel({ category })} />
              <Checkbox label="Series name" checked={label.series} onChange={(s) => setLabel({ series: s })} />
              {pie && <Checkbox label="Percentage" checked={label.percent} onChange={(percent) => setLabel({ percent })} />}
            </div>
            <Select<LabelPosition> label="Position" value={label.position} options={pie ? POSITIONS.filter((p) => ['auto', 'center', 'insideEnd'].includes(p.value)) : POSITIONS} onChange={(position) => setLabel({ position })} />
            <TextField label="Number format" value={label.format ?? ''} placeholder="Same as the chart" options={NUMBER_FORMATS} onCommit={(format) => setLabel({ format: format.trim() || null })} />
          </>
        )}
      </Section>

      {(lines || xy) && !pie && (
        <Section title="Line and marker">
          <div className="sc-row">
            <Select<MarkerSymbol>
              label="Marker"
              value={override.marker?.symbol ?? 'auto'}
              options={[
                { value: 'auto', label: 'Automatic' }, { value: 'none', label: 'None' }, { value: 'circle', label: 'Circle' },
                { value: 'square', label: 'Square' }, { value: 'diamond', label: 'Diamond' }, { value: 'triangle', label: 'Triangle' },
                { value: 'x', label: 'X' }, { value: 'plus', label: 'Plus' }, { value: 'dash', label: 'Dash' },
              ]}
              onChange={(symbol) => set({ marker: symbol === 'auto' ? undefined : { symbol, size: override.marker?.size ?? 7 } })}
            />
            <NumberField label="Size" value={override.marker?.size ?? null} placeholder="7" min={2} max={72} onCommit={(size) => set({ marker: { symbol: override.marker?.symbol ?? 'circle', size: size ?? 7 } })} />
          </div>
          <div className="sc-row">
            <NumberField label="Line width (px)" value={override.lineWidth ?? null} placeholder="2" min={0.25} max={20} onCommit={(lineWidth) => set({ lineWidth: lineWidth ?? undefined })} />
            <Select<LineDash>
              label="Dash"
              value={override.dash ?? 'solid'}
              options={[{ value: 'solid', label: 'Solid' }, { value: 'dash', label: 'Dash' }, { value: 'dot', label: 'Dot' }, { value: 'dashDot', label: 'Dash dot' }, { value: 'longDash', label: 'Long dash' }]}
              onChange={(dash) => set({ dash: dash === 'solid' ? undefined : dash })}
            />
          </div>
          <Checkbox label="Smoothed line" checked={override.smooth === true} onChange={(smooth) => set({ smooth: smooth || undefined })} />
        </Section>
      )}

      {cartesian && (
        <Section title="Columns and stacking">
          {!stacked && (
            <TextField label="Stack group" value={override.stack ?? ''} placeholder="Not stacked" hint="Series with the same group name are stacked on each other." onCommit={(stack) => set({ stack: stack.trim() || undefined })} />
          )}
          <Checkbox label="Invert colour if negative" checked={override.invertIfNegative === true} onChange={(invertIfNegative) => set({ invertIfNegative: invertIfNegative || undefined })} />
        </Section>
      )}

      <Section title={pie ? 'Slices' : 'Points'}>
        <Select
          label={pie ? 'Slice' : 'Point'}
          value={point === null ? '' : String(point)}
          options={[{ value: '', label: 'Choose…' }, ...Array.from({ length: Math.min(pointCount, 500) }, (_, i) => ({ value: String(i), label: pointNames[i] || `Point ${i + 1}` }))]}
          onChange={(value) => setPoint(value === '' ? null : Number(value))}
        />
        {point !== null && (
          <PointEditor
            color={override.points?.[String(point)]?.color ?? seriesColor(spec, series.index)}
            explode={pie ? override.points?.[String(point)]?.explode ?? 0 : null}
            overridden={!!override.points?.[String(point)]}
            onChange={(change) => {
              const points = { ...override.points }
              const next = { ...points[String(point)], ...change }
              if (next.explode === 0) delete next.explode
              if (Object.keys(next).length) points[String(point)] = next
              else delete points[String(point)]
              set({ points: Object.keys(points).length ? points : undefined })
            }}
            onReset={() => {
              const points = { ...override.points }
              delete points[String(point)]
              set({ points: Object.keys(points).length ? points : undefined })
            }}
          />
        )}
      </Section>

      {(cartesian || spec.type === 'scatter') && (
        <TrendlineSection trend={override.trendline} stacked={stacked} onChange={(trendline) => set({ trendline })} />
      )}
      {(cartesian || xy) && !stacked && (
        <>
          <ErrorBarSection title="Error bars" bars={override.errorBars?.y} onChange={(y) => set({ errorBars: tidyBars({ ...override.errorBars, y }) })} />
          {xy && <ErrorBarSection title="X error bars" bars={override.errorBars?.x} onChange={(x) => set({ errorBars: tidyBars({ ...override.errorBars, x }) })} />}
        </>
      )}
    </>
  )
}

function tidyBars(bars: { x?: ErrorBarSpec; y?: ErrorBarSpec }): SeriesOverride['errorBars'] {
  const out: { x?: ErrorBarSpec; y?: ErrorBarSpec } = {}
  if (bars.x) out.x = bars.x
  if (bars.y) out.y = bars.y
  return out.x || out.y ? out : undefined
}

function PointEditor({ color, explode, overridden, onChange, onReset }: {
  color: string
  explode: number | null
  overridden: boolean
  onChange(change: { color?: string; explode?: number }): void
  onReset(): void
}) {
  return (
    <>
      <div className="sc-row">
        <ColorField label="Point colour" value={color} onCommit={(next) => onChange({ color: next })} />
        <span>Fill</span>
        {overridden && <button type="button" className="sc-link" onClick={onReset}>Reset</button>}
      </div>
      {explode !== null && (
        <NumberField label="Point explosion (%)" value={explode} placeholder="0" min={0} max={400} onCommit={(value) => onChange({ explode: value ?? 0 })} />
      )}
    </>
  )
}

const TREND_TYPES = Object.keys(TREND_LABELS) as TrendType[]

function TrendlineSection({ trend, stacked, onChange }: { trend: TrendlineSpec | undefined; stacked: boolean; onChange(trend: TrendlineSpec | undefined): void }) {
  if (stacked) {
    return <Section title="Trendline"><p className="sc-editor__note">Stacked charts have no trendlines (as in Excel).</p></Section>
  }
  const set = (change: Partial<TrendlineSpec>) => onChange({ ...(trend ?? defaultTrendline()), ...change })
  return (
    <Section title="Trendline">
      <Select<'none' | TrendType>
        label="Type"
        value={trend?.type ?? 'none'}
        options={[{ value: 'none', label: 'None' }, ...TREND_TYPES.map((t) => ({ value: t, label: TREND_LABELS[t] }))]}
        onChange={(type) => onChange(type === 'none' ? undefined : { ...(trend ?? defaultTrendline(type)), type })}
      />
      {trend && (
        <>
          {trend.type === 'polynomial' && <NumberField label="Order (2–6)" value={trend.order} min={2} max={6} onCommit={(order) => set({ order: Math.round(order ?? 2) })} />}
          {trend.type === 'movingAverage' && <NumberField label="Period" value={trend.period} min={2} max={255} onCommit={(period) => set({ period: Math.round(period ?? 2) })} />}
          {trend.type !== 'movingAverage' && (
            <>
              <div className="sc-row">
                <NumberField label="Forecast forward" value={trend.forward} placeholder="0" min={0} onCommit={(forward) => set({ forward: forward ?? 0 })} />
                <NumberField label="Backward" value={trend.backward} placeholder="0" min={0} onCommit={(backward) => set({ backward: backward ?? 0 })} />
              </div>
              {(trend.type === 'linear' || trend.type === 'polynomial' || trend.type === 'exponential') && (
                <NumberField label="Set intercept" value={trend.intercept} placeholder="Automatic" onCommit={(intercept) => set({ intercept })} />
              )}
              <Checkbox label="Display equation on chart" checked={trend.showEquation} onChange={(showEquation) => set({ showEquation })} />
              <Checkbox label="Display R-squared value on chart" checked={trend.showR2} onChange={(showR2) => set({ showR2 })} />
            </>
          )}
          <TextField label="Name" value={trend.name} placeholder="Automatic" onCommit={(name) => set({ name })} />
        </>
      )}
    </Section>
  )
}

const ERROR_TYPES = Object.keys(ERROR_BAR_LABELS) as ErrorBarType[]

function ErrorBarSection({ title, bars, onChange }: { title: string; bars: ErrorBarSpec | undefined; onChange(bars: ErrorBarSpec | undefined): void }) {
  const set = (change: Partial<ErrorBarSpec>) => onChange({ ...(bars ?? defaultErrorBars()), ...change })
  return (
    <Section title={title}>
      <Select<'none' | ErrorBarType>
        label="Amount"
        value={bars?.type ?? 'none'}
        options={[{ value: 'none', label: 'None' }, ...ERROR_TYPES.map((t) => ({ value: t, label: ERROR_BAR_LABELS[t] }))]}
        onChange={(type) => onChange(type === 'none' ? undefined : { ...(bars ?? defaultErrorBars(type)), type, value: bars && bars.type === type ? bars.value : defaultErrorBars(type).value })}
      />
      {bars && (
        <>
          {bars.type !== 'stderr' && bars.type !== 'custom' && (
            <NumberField
              label={bars.type === 'percent' ? 'Percentage' : bars.type === 'stddev' ? 'Standard deviations' : 'Fixed value'}
              value={bars.value}
              min={0}
              onCommit={(value) => set({ value: value ?? 0 })}
            />
          )}
          {bars.type === 'custom' && (
            <>
              <TextField label="Positive error values" value={bars.plus} placeholder="Sheet1!E2:E9" lazy onCommit={(plus) => set({ plus: plus.trim().replace(/^=/, '') })} />
              <TextField label="Negative error values" value={bars.minus} placeholder="Sheet1!F2:F9" lazy onCommit={(minus) => set({ minus: minus.trim().replace(/^=/, '') })} />
            </>
          )}
          <Select
            label="Direction"
            value={bars.direction}
            options={[{ value: 'both', label: 'Both' }, { value: 'plus', label: 'Plus' }, { value: 'minus', label: 'Minus' }]}
            onChange={(direction) => set({ direction: direction as ErrorBarSpec['direction'] })}
          />
          <Checkbox label="Caps" checked={bars.cap} onChange={(cap) => set({ cap })} />
        </>
      )}
    </Section>
  )
}
