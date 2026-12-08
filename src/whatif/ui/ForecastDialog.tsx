/**
 * Forecast Sheet: describes the selected series (step, missing points,
 * duplicates) and collects Excel's options before the sheet is created.
 */
import { useMemo, useState } from 'react'
import type { DialogContext, WhatIfController } from '../controller'
import { getController } from '../current'
import {
  type Aggregation, defaultPeriods, describeStep, extendTimeline, type ForecastOptions, isoToSerial, periodsUntil, serialToISO,
} from '../forecast'
import { parseConstant, parseRef } from '../refs'
import type { ForecastPreview } from '../service'
import { Button, Buttons, DialogForm, ErrorText, Field, RefField } from './common'

const AGGREGATION_LABELS: Record<Aggregation, string> = {
  average: 'Average', count: 'Count', counta: 'CountA', max: 'Max', median: 'Median', min: 'Min', sum: 'Sum',
}

export function ForecastDialog() {
  const controller = getController()
  const context = useMemo(() => controller?.context() ?? null, [controller])
  if (!controller || !context) return null
  return <ForecastForm controller={controller} context={context} />
}

function ForecastForm({ controller, context }: { controller: WhatIfController; context: DialogContext }) {
  const { service } = controller
  const [source, setSource] = useState(() => {
    const workbook = service.activeUnitId()
    const selection = context.selection
    if (!selection || workbook !== context.unitId) return ''
    return controller.refText(selection, context)
  })
  const [end, setEnd] = useState<string | null>(null)
  const [method, setMethod] = useState<'ets' | 'linear'>('ets')
  const [bounds, setBounds] = useState(true)
  const [confidence, setConfidence] = useState('95')
  const [seasonAuto, setSeasonAuto] = useState(true)
  const [season, setSeason] = useState('4')
  const [completion, setCompletion] = useState<'interpolate' | 'zeros'>('interpolate')
  const [aggregation, setAggregation] = useState<Aggregation>('average')
  const [chart, setChart] = useState(true)
  const [error, setError] = useState<string | null>(null)
  const [busy, setBusy] = useState(false)

  const range = useMemo(() => parseRef(source, context.sheets, context.sheetId), [source, context])
  const preview: ForecastPreview | string | null = useMemo(() => {
    if (!range) return null
    try {
      return service.previewForecast(range, context.unitId)
    } catch (problem) {
      return controller.describe(problem)
    }
  }, [range, service, controller, context.unitId])
  const series = typeof preview === 'object' && preview ? preview : null
  const last = series ? Math.max(...series.series.timeline) : 0
  const proposedEnd = useMemo(() => {
    if (!series?.step) return ''
    const points = extendTimeline(last, series.step, defaultPeriods(series.series.timeline.length))
    const final = points[points.length - 1]
    return series.isDate ? serialToISO(final) : String(final)
  }, [series, last])
  const endText = end ?? proposedEnd

  const close = () => {
    controller.close('forecast-sheet')
    controller.focusGrid()
  }

  const create = async () => {
    if (!range) return setError('Source range: enter two columns or two rows, such as A1:B25.')
    if (!series) return setError(typeof preview === 'string' ? preview : 'Select the series to forecast.')
    if (!series.step) return setError('The timeline has no consistent step. Dates must be evenly spaced: every day, week, month, quarter or year.')
    const target = series.isDate ? isoToSerial(endText) : parseConstant(endText)
    if (typeof target !== 'number') return setError(series.isDate ? 'Forecast end: enter a date as yyyy-mm-dd.' : 'Forecast end: enter a number.')
    if (target <= last) return setError('Forecast end must be after the last point of the timeline.')
    const level = parseConstant(confidence)
    const period = parseConstant(season)
    const options: ForecastOptions = {
      method,
      bounds,
      confidence: typeof level === 'number' ? level / 100 : NaN,
      seasonality: seasonAuto ? 'auto' : typeof period === 'number' ? period : NaN,
      completion,
      aggregation,
      periods: periodsUntil(last, target, series.step),
    }
    setBusy(true)
    try {
      await controller.createForecast(range, options, chart)
      close()
    } catch (problem) {
      setError(controller.describe(problem))
      setBusy(false)
    }
  }

  const summary = typeof preview === 'string'
    ? preview
    : !series
      ? 'Select a timeline and its values.'
      : !series.step
        ? `${series.series.timeline.length} points; the timeline has no consistent step.`
        : `${series.series.timeline.length} points, one every ${describeStep(series.step)}`
          + `; ${series.step.missing} missing, ${series.step.duplicates} duplicate${series.step.duplicates === 1 ? '' : 's'}.`
  const ets = method === 'ets'

  return (
    <DialogForm label="Create Forecast Worksheet" onSubmit={() => void create()} onCancel={close}>
      <RefField label="Source range:" value={source} onChange={(text) => { setSource(text); setEnd(null) }} controller={controller} context={context} autoFocus hint={summary} />
      <Field label="Forecast end:" hint={series?.isDate ? 'A date, as yyyy-mm-dd' : undefined}>
        {(id) => <input id={id} className="wi-input" type="text" autoComplete="off" value={endText} onChange={(event) => setEnd(event.target.value)} />}
      </Field>
      <Field label="Forecast using:">
        {(id) => (
          <select id={id} className="wi-select" value={method} onChange={(event) => setMethod(event.target.value as 'ets' | 'linear')}>
            <option value="ets">Exponential smoothing (FORECAST.ETS)</option>
            <option value="linear">Linear trend (FORECAST.LINEAR)</option>
          </select>
        )}
      </Field>
      <Field label="Confidence interval:">
        {(id) => (
          <div className="wi-inline">
            <input type="checkbox" aria-label="Include confidence bounds" checked={bounds} onChange={(event) => setBounds(event.target.checked)} />
            <input id={id} className="wi-input" type="text" inputMode="decimal" value={confidence} disabled={!bounds} onChange={(event) => setConfidence(event.target.value)} />
            <span>%</span>
          </div>
        )}
      </Field>
      <Field label="Seasonality:">
        {(id) => (
          <div className="wi-inline">
            <label className="wi-check">
              <input type="checkbox" checked={seasonAuto} disabled={!ets} onChange={(event) => setSeasonAuto(event.target.checked)} />
              Detect automatically
            </label>
            <input id={id} className="wi-input" type="text" inputMode="numeric" aria-label="Season length in points" value={season} disabled={!ets || seasonAuto} onChange={(event) => setSeason(event.target.value)} />
          </div>
        )}
      </Field>
      <Field label="Fill missing points:">
        {(id) => (
          <select id={id} className="wi-select" value={completion} disabled={!ets} onChange={(event) => setCompletion(event.target.value as 'interpolate' | 'zeros')}>
            <option value="interpolate">Interpolation</option>
            <option value="zeros">Zeros</option>
          </select>
        )}
      </Field>
      <Field label="Aggregate duplicates:">
        {(id) => (
          <select id={id} className="wi-select" value={aggregation} disabled={!ets} onChange={(event) => setAggregation(event.target.value as Aggregation)}>
            {(Object.keys(AGGREGATION_LABELS) as Aggregation[]).map((key) => <option key={key} value={key}>{AGGREGATION_LABELS[key]}</option>)}
          </select>
        )}
      </Field>
      <label className="wi-check">
        <input type="checkbox" checked={chart} onChange={(event) => setChart(event.target.checked)} />
        Insert a line chart of the forecast
      </label>
      <ErrorText>{error}</ErrorText>
      <Buttons>
        <Button primary submit disabled={busy}>Create</Button>
        <Button onClick={close}>Cancel</Button>
      </Buttons>
    </DialogForm>
  )
}
