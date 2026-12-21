/** The four tabs of the chart editor: Type, Data, Elements and Style. */
import { askText } from '../../app/ask-text'
import type { ChartController, ChartRef } from '../controller'
import type { ChartTable } from '../data'
import {
  type AxisSpec, CHART_LABELS, type ChartOptions, type ChartSpec, type ChartType, changeType, type DataTableSpec, type LegendPosition,
  type PaletteId, type SeriesKind, type SeriesOverride, dataTableShown, subtypeLabel, supportsDataTable,
} from '../model'
import { comboKind } from '../options/cartesian'
import { PALETTE_LABELS, PALETTES, seriesColor, visibleSeries } from '../options/common'
import { guessTotals, totalIndexes } from '../options/waterfall'
import { stockColors, stockLayout } from '../options/stock'
import { formatSourceRef, parseSourceRef } from '../ranges'
import { Checkbox, ColorField, NUMBER_FORMATS, NumberField, Section, Select, Slider, TextField } from './fields'
import { Thumbnail } from './thumbnails'
import { ChartStyleSection } from './styles'
import { useRef, useState } from 'react'
import {
  addTemplate, applyTemplate, type ChartTemplate, loadTemplates, readTemplates, removeTemplate, templatesToJson, toTemplate,
} from '../templates'

export interface PanelProps {
  controller: ChartController
  chart: ChartRef
  table: ChartTable
  update(change: Partial<ChartSpec> | ((spec: ChartSpec) => ChartSpec)): void
}

const GALLERY: Array<{ label: string; items: Array<[ChartType, string]> }> = [
  { label: 'Column', items: [['column', 'clustered'], ['column', 'stacked'], ['column', 'percent']] },
  { label: 'Bar', items: [['bar', 'clustered'], ['bar', 'stacked'], ['bar', 'percent']] },
  { label: 'Line', items: [['line', 'plain'], ['line', 'markers'], ['line', 'smooth'], ['line', 'stacked'], ['line', 'step']] },
  { label: 'Area', items: [['area', 'plain'], ['area', 'stacked'], ['area', 'percent']] },
  { label: 'Pie', items: [['pie', 'pie'], ['pie', 'doughnut']] },
  { label: 'Scatter', items: [['scatter', 'markers'], ['scatter', 'lines'], ['bubble', 'default']] },
  { label: 'Radar', items: [['radar', 'line'], ['radar', 'filled']] },
  { label: 'Stock', items: [['stock', 'hlc'], ['stock', 'ohlc'], ['stock', 'vhlc'], ['stock', 'vohlc']] },
  { label: 'Statistical', items: [['histogram', 'histogram'], ['histogram', 'pareto'], ['boxplot', 'default']] },
  { label: 'Other', items: [['combo', 'default'], ['waterfall', 'default'], ['funnel', 'default'], ['treemap', 'default'], ['sunburst', 'default'], ['heatmap', 'default'], ['gauge', 'default']] },
  { label: 'Map', items: [['map', 'world'], ['map', 'us']] },
]

const withOptions = (change: Partial<ChartOptions>) => (spec: ChartSpec): ChartSpec => ({ ...spec, options: { ...spec.options, ...change } })

function withSeries(index: number, change: Partial<SeriesOverride>) {
  return (spec: ChartSpec): ChartSpec => {
    const next: SeriesOverride = { ...spec.series[String(index)], ...change }
    // An emptied setting goes back to "automatic" rather than being stored as blank.
    for (const key of Object.keys(next) as Array<keyof SeriesOverride>) {
      if (next[key] === undefined || next[key] === '') delete next[key]
    }
    const series = { ...spec.series }
    if (Object.keys(next).length) series[String(index)] = next
    else delete series[String(index)]
    return { ...spec, series }
  }
}

function withAxis(key: 'x' | 'y' | 'y2', change: Partial<AxisSpec>) {
  return (spec: ChartSpec): ChartSpec => ({ ...spec, axes: { ...spec.axes, [key]: { ...spec.axes[key], ...change } } })
}

// ------------------------------------------------------------------- Type

export function TypePanel({ chart, table, update }: PanelProps) {
  const { spec } = chart
  const choose = (type: ChartType, subtype: string) => update((current) => {
    const next = changeType(current, type, subtype)
    // A waterfall with rows named "Total" starts with them drawn as totals.
    if (type === 'waterfall' && current.type !== 'waterfall' && !next.options.totals.length) {
      const totals = guessTotals(table.categories)
      return { ...next, options: { ...next.options, totals, totalLabels: totals.map((i) => table.categories[i]) } }
    }
    return next
  })

  return (
    <>
      {GALLERY.map((group) => (
        <Section key={group.label} title={group.label}>
          <div className="sc-gallery" role="group" aria-label={`${group.label} charts`}>
            {group.items.map(([type, subtype]) => {
              const selected = spec.type === type && spec.subtype === subtype
              const label = subtypeLabel(type, subtype)
              return (
                <button
                  key={`${type}/${subtype}`}
                  type="button"
                  className={`sc-gallery__item${selected ? ' sc-gallery__item--selected' : ''}`}
                  title={label}
                  aria-label={label}
                  aria-pressed={selected}
                  onClick={() => choose(type, subtype)}
                >
                  <Thumbnail type={type} subtype={subtype} />
                </button>
              )
            })}
          </div>
        </Section>
      ))}
      <TemplatesSection chart={chart} update={update} />
      <TypeOptions chart={chart} table={table} update={update} />
    </>
  )
}

/** Save as template, apply a saved template, and move templates in and out as JSON files. */
function TemplatesSection({ chart, update }: Pick<PanelProps, 'chart' | 'update'>) {
  const [templates, setTemplates] = useState<ChartTemplate[]>(() => loadTemplates())
  const [message, setMessage] = useState<string | null>(null)
  const file = useRef<HTMLInputElement>(null)
  const save = async () => {
    const name = await askText({ title: 'Save as template', label: 'Template name', initial: chart.spec.title || 'My chart template', okLabel: 'Save' })
    if (name === null) return
    setTemplates(addTemplate(toTemplate(chart.spec, name)))
    setMessage(`Saved "${name.trim() || 'Chart template'}".`)
  }
  const exportFile = () => {
    const blob = new Blob([templatesToJson(templates)], { type: 'application/json' })
    const link = document.createElement('a')
    link.href = URL.createObjectURL(blob)
    link.download = 'chart-templates.json'
    link.click()
    setTimeout(() => URL.revokeObjectURL(link.href), 1000)
  }
  const importFile = async (input: HTMLInputElement) => {
    const chosen = input.files?.[0]
    input.value = ''
    if (!chosen) return
    try {
      const read = readTemplates(JSON.parse(await chosen.text()))
      let list = templates
      for (const template of read) list = addTemplate(template)
      setTemplates(list)
      setMessage(read.length ? `Imported ${read.length} template(s).` : 'No chart templates were found in that file.')
    } catch {
      setMessage('That file is not a chart template file.')
    }
  }
  return (
    <Section title="Templates">
      {templates.length > 0 && (
        <ul className="sc-series">
          {templates.map((template) => (
            <li key={template.name} className="sc-series__item sc-series__item--color">
              <span className="sc-series__name">{template.name}</span>
              <button type="button" className="sc-link" onClick={() => update((spec) => applyTemplate(spec, template))}>Apply</button>
              <button type="button" className="sc-link" onClick={() => setTemplates(removeTemplate(template.name))}>Delete</button>
            </li>
          ))}
        </ul>
      )}
      <div className="sc-row">
        <button type="button" className="sc-button" onClick={save}>Save as template…</button>
        <button type="button" className="sc-button" onClick={exportFile} disabled={!templates.length}>Export…</button>
        <button type="button" className="sc-button" onClick={() => file.current?.click()}>Import…</button>
      </div>
      <input ref={file} type="file" accept="application/json,.json" hidden onChange={(event) => void importFile(event.currentTarget)} />
      {message && <p className="sc-editor__note" role="status">{message}</p>}
      <p className="sc-editor__note">Changing the chart type keeps titles, colours, axes and series settings.</p>
    </Section>
  )
}

/** Settings that only one chart type has. */
function TypeOptions({ chart, table, update }: Omit<PanelProps, 'controller'>) {
  const { spec } = chart
  const { options } = spec
  const title = `${CHART_LABELS[spec.type]} options`

  if (spec.type === 'pie' && spec.subtype === 'doughnut') {
    return (
      <Section title={title}>
        <Slider label="Hole size" value={options.holeSize} min={10} max={90} step={5} suffix="%" onChange={(holeSize) => update(withOptions({ holeSize }))} />
      </Section>
    )
  }
  if (spec.type === 'stock') {
    const stock = options.stock ?? {}
    const colors = stockColors(spec)
    const layout = stockLayout(spec, table)
    const candles = spec.subtype === 'ohlc' || spec.subtype === 'vohlc'
    const withVolume = spec.subtype === 'vhlc' || spec.subtype === 'vohlc'
    const setStock = (patch: Partial<NonNullable<typeof options.stock>>) => update((current) => {
      const next = { ...current.options.stock, ...patch }
      for (const key of Object.keys(next) as Array<keyof typeof next>) if (next[key] === undefined) delete next[key]
      return { ...current, options: { ...current.options, stock: Object.keys(next).length ? next : undefined } }
    })
    return (
      <Section title={title}>
        {'error' in layout && <p className="sc-editor__note" role="alert">{layout.error}</p>}
        <ColorField label={candles ? 'Up candles (close above open)' : 'High-low lines'} value={stock.up ?? (candles ? colors.up.fill : colors.line)} onCommit={(up) => setStock({ up })} />
        {candles && <ColorField label="Down candles (close below open)" value={stock.down ?? colors.down.fill} onCommit={(down) => setStock({ down })} />}
        {(stock.up || stock.down) && <button type="button" className="sc-button" onClick={() => setStock({ up: undefined, down: undefined })}>Excel's black and white</button>}
        {withVolume && (
          <Select<'secondary' | 'panel'>
            label="Volume axis"
            value={stock.volumeAxis ?? 'secondary'}
            options={[{ value: 'secondary', label: 'Secondary axis, behind the prices (Excel)' }, { value: 'panel', label: 'Panel under the prices' }]}
            onChange={(volumeAxis) => setStock({ volumeAxis: volumeAxis === 'secondary' ? undefined : volumeAxis })}
          />
        )}
        {!withVolume && options.volume && (
          <Checkbox label="Volume panel (a Volume column after the prices, from an older version of this chart)" checked={options.volume} onChange={(volume) => update(withOptions({ volume }))} />
        )}
        <Select<'text' | 'date'>
          label="Date axis"
          value={spec.axes.x.kind === 'date' ? 'date' : 'text'}
          options={[{ value: 'text', label: 'Trading days side by side (no gaps)' }, { value: 'date', label: 'Calendar dates (gaps for non-trading days)' }]}
          onChange={(kind) => update(withAxis('x', { kind }))}
        />
      </Section>
    )
  }
  if (spec.type === 'histogram') {
    return (
      <Section title={title}>
        <Select
          label="Bins"
          value={options.binRule}
          options={[
            { value: 'auto', label: 'Automatic (Freedman–Diaconis)' },
            { value: 'scott', label: 'Automatic (Scott)' },
            { value: 'count', label: 'Number of bins' },
            { value: 'width', label: 'Bin width' },
          ]}
          onChange={(binRule) => update(withOptions({ binRule }))}
        />
        {options.binRule === 'count' && (
          <NumberField label="Number of bins" value={options.binCount} min={1} max={500} placeholder="10" onCommit={(value) => update(withOptions({ binCount: Math.round(value ?? 10) }))} />
        )}
        {options.binRule === 'width' && (
          <NumberField label="Bin width" value={options.binWidth} min={1e-9} placeholder="1" onCommit={(value) => update(withOptions({ binWidth: value ?? 1 }))} />
        )}
        <Select
          label="Bin edges"
          value={options.binClosed}
          options={[{ value: 'right', label: '(a, b]: edge values in the lower bin (Excel)' }, { value: 'left', label: '[a, b): edge values in the upper bin' }]}
          onChange={(binClosed) => update(withOptions({ binClosed }))}
        />
      </Section>
    )
  }
  if (spec.type === 'boxplot') {
    return (
      <Section title={title}>
        <Select
          label="Quartile calculation"
          value={options.quartiles}
          options={[{ value: 'exclusive', label: 'Exclusive median' }, { value: 'inclusive', label: 'Inclusive median' }]}
          onChange={(quartiles) => update(withOptions({ quartiles }))}
        />
        <Checkbox label="Show outliers as points" checked={options.outliers} onChange={(outliers) => update(withOptions({ outliers }))} />
        <Checkbox label="Show mean markers" checked={options.meanMarker} onChange={(meanMarker) => update(withOptions({ meanMarker }))} />
      </Section>
    )
  }
  if (spec.type === 'map') {
    return (
      <Section title={title}>
        <Select
          label="Map"
          value={spec.subtype}
          options={[{ value: 'world', label: 'Countries of the world' }, { value: 'us', label: 'US states' }]}
          onChange={(subtype) => update({ subtype })}
        />
        <Select
          label="Colours"
          value={options.mapScale}
          options={[{ value: 'sequential', label: 'Sequential (one colour, light to dark)' }, { value: 'diverging', label: 'Diverging (two colours around a midpoint)' }]}
          onChange={(mapScale) => update(withOptions({ mapScale }))}
        />
        {options.mapScale === 'diverging' && <NumberField label="Midpoint" value={options.mapMid} placeholder="0" onCommit={(mapMid) => update(withOptions({ mapMid }))} />}
        <p className="sc-editor__note">Regions are matched by name or by ISO code (countries) or postal code (states).</p>
      </Section>
    )
  }
  if (spec.type === 'gauge') {
    return (
      <Section title={title}>
        <div className="sc-row">
          <NumberField label="Minimum" value={options.gaugeMin} placeholder="0" onCommit={(value) => update(withOptions({ gaugeMin: value ?? 0 }))} />
          <NumberField label="Maximum" value={options.gaugeMax} onCommit={(gaugeMax) => update(withOptions({ gaugeMax }))} />
        </div>
      </Section>
    )
  }
  if (spec.type === 'waterfall') {
    const shown = table.categories.slice(0, 60)
    const current = totalIndexes(spec, table.categories)
    return (
      <Section title="Totals">
        <p className="sc-editor__note">Ticked columns are drawn from zero as totals instead of as a change.</p>
        <div className="sc-checklist">
          {shown.map((label, i) => (
            <Checkbox
              key={i}
              label={label || `Row ${i + 1}`}
              checked={current.includes(i)}
              onChange={(checked) => {
                // Totals are stored by category name so they stay on their rows when rows are inserted.
                const totals = checked ? [...current, i].sort((a, b) => a - b) : current.filter((n) => n !== i)
                update(withOptions({ totals, totalLabels: totals.map((n) => table.categories[n]) }))
              }}
            />
          ))}
        </div>
      </Section>
    )
  }
  return null
}

// ------------------------------------------------------------------- Data

export function DataPanel({ controller, chart, table, update }: PanelProps) {
  const { spec } = chart
  const ownSheet = spec.source.sheetId === chart.sheetId
  const sheetName = controller.sheetName(chart.unitId, spec.source.sheetId)
  const reference = sheetName === null ? '#REF!' : formatSourceRef(ownSheet ? null : sheetName, spec.source.range)
  const byColumns = table.orientation === 'columns'
  const combo = spec.type === 'combo'
  const shown = visibleSeries(spec, table)

  const setSource = (text: string): boolean => {
    const parsed = parseSourceRef(text)
    if (!parsed) return false
    const sheetId = parsed.sheet === null ? (sheetName === null ? chart.sheetId : spec.source.sheetId) : controller.sheetIdByName(chart.unitId, parsed.sheet)
    if (!sheetId) return false
    update({ source: { sheetId, range: parsed.range } })
    return true
  }

  return (
    <>
      <Section title="Source">
        <TextField
          label="Data range"
          value={reference}
          placeholder="A1:D10 or Sheet2!A1:D10"
          hint="Type a range, or select cells and use the button."
          error={sheetName === null ? 'The sheet this chart reads from was deleted.' : null}
          lazy
          onCommit={setSource}
        />
        <button
          type="button"
          className="sc-button"
          onClick={() => {
            const selection = controller.activeSelection()
            if (selection) update({ source: selection })
          }}
        >
          Use current selection
        </button>
      </Section>

      <Section title="Layout">
        <div className="sc-stack">
          <Select
            label="Series are in"
            value={spec.orientation}
            options={[
              { value: 'auto', label: `Automatic (${byColumns ? 'columns' : 'rows'})` },
              { value: 'columns', label: 'Columns' },
              { value: 'rows', label: 'Rows' },
            ]}
            onChange={(orientation) => update({ orientation })}
          />
          <button type="button" className="sc-button" onClick={() => update({ orientation: byColumns ? 'rows' : 'columns' })}>
            Switch rows / columns
          </button>
        </div>
        <Checkbox
          label={byColumns ? 'First row is headers' : 'First column is headers'}
          checked={table.hasHeaders}
          onChange={(headers) => update({ headers })}
        />
        <Checkbox
          label={byColumns ? 'First column is categories' : 'First row is categories'}
          checked={table.hasCategories}
          onChange={(categories) => update({ categories })}
        />
        <Checkbox
          label="Show data in hidden rows and columns"
          checked={spec.includeHidden === true}
          onChange={(includeHidden) => update({ includeHidden: includeHidden || undefined })}
        />
      </Section>

      <Section title="Series">
        {table.series.length === 0 && <p className="sc-editor__note">No numbers were found in this range.</p>}
        <ul className="sc-series">
          {table.series.map((series) => {
            const override = spec.series[String(series.index)] ?? {}
            const position = shown.indexOf(series)
            const kind = combo && position >= 0 ? comboKind(spec, series, position, shown.length) : 'column'
            return (
              <li key={series.index} className="sc-series__item">
                <div className="sc-series__main">
                  <ColorField
                    label={`Colour of ${override.name || series.name}`}
                    value={seriesColor(spec, series.index)}
                    onCommit={(color) => update(withSeries(series.index, { color }))}
                  />
                  <TextField
                    label={`Name of series ${series.index + 1}`}
                    value={override.name ?? ''}
                    placeholder={series.name}
                    onCommit={(name) => update(withSeries(series.index, { name: name.trim() || undefined }))}
                  />
                  <Checkbox label="Show" checked={!override.hidden} onChange={(show) => update(withSeries(series.index, { hidden: show ? undefined : true }))} />
                </div>
                {combo && (
                  <div className="sc-series__extra">
                    <Select<SeriesKind>
                      label={`Type of ${override.name || series.name}`}
                      compact
                      value={kind}
                      options={[{ value: 'column', label: 'Column' }, { value: 'line', label: 'Line' }, { value: 'area', label: 'Area' }]}
                      onChange={(next) => update(withSeries(series.index, { kind: next }))}
                    />
                    <Checkbox
                      label="Secondary axis"
                      checked={override.secondary === true}
                      onChange={(secondary) => update(withSeries(series.index, { secondary: secondary || undefined }))}
                    />
                  </div>
                )}
              </li>
            )
          })}
        </ul>
      </Section>
    </>
  )
}

// --------------------------------------------------------------- Elements

/** Which axes a chart type has, and what they are called in the editor. */
function axesOf(type: ChartType): { x?: string; y?: string; xIsValue?: boolean } {
  switch (type) {
    case 'pie': case 'funnel': case 'treemap': case 'sunburst': case 'gauge':
      return {}
    case 'radar':
      return { y: 'Scale' }
    case 'scatter': case 'bubble':
      return { x: 'X axis', y: 'Y axis', xIsValue: true }
    case 'heatmap':
      return { x: 'Column axis', y: 'Row axis' }
    case 'bar':
      return { x: 'Category axis (vertical)', y: 'Value axis (horizontal)' }
    default:
      return { x: 'Category axis', y: 'Value axis' }
  }
}

/** Whether the legend shows when it is left on automatic; mirrors the option builders. */
function legendByDefault(spec: ChartSpec, table: ChartTable): boolean {
  switch (spec.type) {
    case 'pie': case 'waterfall': case 'heatmap':
      return true
    case 'funnel': case 'treemap': case 'sunburst': case 'gauge': case 'stock':
      return false
    case 'histogram':
      return spec.subtype === 'pareto'
    default:
      return visibleSeries(spec, table).length > 1
  }
}

interface AxisSectionProps {
  axisKey: 'x' | 'y' | 'y2'
  title: string
  axis: AxisSpec
  /** The axis is a number scale: bounds, format and log apply. */
  numeric: boolean
  /** The axis can carry a title. */
  titled?: boolean
  gridlines?: boolean
  /** Category axis of a chart whose categories may be dates. */
  dates?: boolean
  update: PanelProps['update']
}

function AxisSection({ axisKey, title, axis, numeric, titled = true, gridlines = true, dates = false, update }: AxisSectionProps) {
  const set = (change: Partial<AxisSpec>) => update(withAxis(axisKey, change))
  const ticks = [{ value: 'none', label: 'None' }, { value: 'out', label: 'Outside' }, { value: 'in', label: 'Inside' }, { value: 'cross', label: 'Cross' }] as const
  return (
    <Section title={title}>
      {titled && <TextField label="Title" value={axis.title} onCommit={(text) => update(withAxis(axisKey, { title: text }))} />}
      {dates && (
        <Select<AxisSpec['kind']>
          label="Axis type"
          value={axis.kind}
          options={[{ value: 'auto', label: 'Automatic (date axis for dates)' }, { value: 'date', label: 'Date axis' }, { value: 'text', label: 'Text axis' }]}
          onChange={(kind) => set({ kind })}
        />
      )}
      {numeric && (
        <>
          <div className="sc-row">
            <NumberField label="Minimum" value={axis.min} onCommit={(min) => update(withAxis(axisKey, { min }))} />
            <NumberField label="Maximum" value={axis.max} onCommit={(max) => update(withAxis(axisKey, { max }))} />
          </div>
          {titled && (
            <>
              <TextField
                label="Number format"
                value={axis.format ?? ''}
                placeholder="Same as the cells"
                options={NUMBER_FORMATS}
                onCommit={(format) => update(withAxis(axisKey, { format: format.trim() || null }))}
              />
              <Checkbox label="Logarithmic scale" checked={axis.log} onChange={(log) => update(withAxis(axisKey, { log }))} />
            </>
          )}
        </>
      )}
      {gridlines && <Checkbox label="Gridlines" checked={axis.gridlines} onChange={(show) => update(withAxis(axisKey, { gridlines: show }))} />}
      {gridlines && <Checkbox label="Minor gridlines" checked={axis.minorGridlines} onChange={(minorGridlines) => set({ minorGridlines })} />}
      <Checkbox label={numeric ? 'Values in reverse order' : 'Categories in reverse order'} checked={axis.reverse} onChange={(reverse) => set({ reverse })} />
      {numeric && titled && (
        <>
          <div className="sc-row">
            <Select<AxisSpec['displayUnits']>
              label="Display units"
              value={axis.displayUnits}
              options={[{ value: 'none', label: 'None' }, { value: 'hundreds', label: 'Hundreds' }, { value: 'thousands', label: 'Thousands' }, { value: 'millions', label: 'Millions' }, { value: 'billions', label: 'Billions' }]}
              onChange={(displayUnits) => set({ displayUnits })}
            />
            {axis.log && <NumberField label="Log base" value={axis.logBase} placeholder="10" min={2} max={1000} onCommit={(logBase) => set({ logBase: logBase ?? 10 })} />}
          </div>
          <NumberField label="Horizontal axis crosses at" value={axis.crossesAt} placeholder="Automatic" onCommit={(crossesAt) => set({ crossesAt })} />
        </>
      )}
      <div className="sc-row">
        <Select<AxisSpec['majorTicks']> label="Major tick marks" value={axis.majorTicks} options={ticks} onChange={(majorTicks) => set({ majorTicks })} />
        <Select<AxisSpec['minorTicks']> label="Minor tick marks" value={axis.minorTicks} options={ticks} onChange={(minorTicks) => set({ minorTicks })} />
      </div>
      <NumberField label="Label angle (°)" value={axis.labelRotation} placeholder="Automatic" min={-90} max={90} onCommit={(labelRotation) => set({ labelRotation })} />
    </Section>
  )
}

export function ElementsPanel({ chart, table, update }: PanelProps) {
  const { spec } = chart
  const names = axesOf(spec.type)
  const legendShown = spec.legend.show === 'auto' ? legendByDefault(spec, table) : spec.legend.show
  const shown = visibleSeries(spec, table)
  const autoTitle = shown.length === 1 && table.hasHeaders ? shown[0].name : ''
  const heatmap = spec.type === 'heatmap'
  const hasSecondary = spec.type === 'combo' && Object.values(spec.series).some((series) => series.secondary)

  return (
    <>
      <Section title="Titles">
        <TextField
          label="Chart title"
          value={spec.title ?? ''}
          placeholder={autoTitle || 'None'}
          onCommit={(text) => update({ title: text === '' ? null : text })}
        />
        <TextField
          label="Title from a cell"
          value={spec.titleRef ?? ''}
          placeholder="=Sheet1!A1"
          hint="The title follows that cell as it changes."
          lazy
          onCommit={(text) => {
            const trimmed = text.trim()
            if (!trimmed) {
              update({ titleRef: null })
              return true
            }
            if (!parseSourceRef(trimmed)) return false
            update({ titleRef: trimmed.startsWith('=') ? trimmed : `=${trimmed}` })
            return true
          }}
        />
        <TextField label="Subtitle" value={spec.subtitle} placeholder="None" onCommit={(subtitle) => update({ subtitle })} />
      </Section>

      <Section title="Legend">
        <Checkbox label="Show legend" checked={legendShown} onChange={(show) => update({ legend: { ...spec.legend, show } })} />
        {dataTableShown(spec) && spec.dataTable.showLegendKeys && <p className="sc-editor__note">Hidden while the data table shows legend keys.</p>}
        {spec.type !== 'heatmap' && (
          <Select<LegendPosition>
            label="Position"
            value={spec.legend.position}
            options={[{ value: 'bottom', label: 'Bottom' }, { value: 'top', label: 'Top' }, { value: 'right', label: 'Right' }, { value: 'left', label: 'Left' }]}
            onChange={(position) => update({ legend: { ...spec.legend, position } })}
          />
        )}
      </Section>

      <DataTableSection spec={spec} update={update} />

      <Section title="Data labels">
        <Checkbox label="Show values on the chart" checked={spec.dataLabels} onChange={(dataLabels) => update({ dataLabels })} />
        <TextField
          label="Number format for labels and tooltips"
          value={spec.labelFormat ?? ''}
          placeholder="Same as the axis"
          options={NUMBER_FORMATS}
          onCommit={(format) => update({ labelFormat: format.trim() || null })}
        />
      </Section>

      {names.x && <AxisSection axisKey="x" title={names.x} axis={spec.axes.x} numeric={names.xIsValue === true} gridlines={!heatmap} dates={table.categoryKind === 'date' && ['line', 'area', 'column', 'combo'].includes(spec.type)} update={update} />}
      {names.y && <AxisSection axisKey="y" title={names.y} axis={spec.axes.y} numeric={!heatmap} titled={spec.type !== 'radar'} gridlines={!heatmap} update={update} />}
      {hasSecondary && <AxisSection axisKey="y2" title="Secondary value axis" axis={spec.axes.y2} numeric update={update} />}
    </>
  )
}

/** Excel's data table under the plot (Add Chart Element > Data Table). */
function DataTableSection({ spec, update }: { spec: ChartSpec; update: PanelProps['update'] }) {
  const supported = supportsDataTable(spec.type)
  const table = spec.dataTable
  const set = (change: Partial<DataTableSpec>) => update((current) => ({ ...current, dataTable: { ...current.dataTable, ...change } }))
  const off = !supported || !table.show
  return (
    <Section title="Data table">
      <Checkbox label="Show data table" checked={supported && table.show} disabled={!supported} onChange={(show) => set({ show })} />
      {!supported && <p className="sc-editor__note">Only column, bar, line, area and combo charts have a data table (as in Excel).</p>}
      <Checkbox label="With legend keys (replaces the legend)" checked={table.showLegendKeys} disabled={off} onChange={(showLegendKeys) => set({ showLegendKeys })} />
      <Checkbox label="Horizontal borders" checked={table.horizontalBorders} disabled={off} onChange={(horizontalBorders) => set({ horizontalBorders })} />
      <Checkbox label="Vertical borders" checked={table.verticalBorders} disabled={off} onChange={(verticalBorders) => set({ verticalBorders })} />
      <Checkbox label="Outline" checked={table.outline} disabled={off} onChange={(outline) => set({ outline })} />
    </Section>
  )
}

// ------------------------------------------------------------------ Style

export function StylePanel(props: PanelProps) {
  const { chart, table, update } = props
  const { spec } = chart
  const palettes = Object.keys(PALETTES) as PaletteId[]
  const bars = spec.type === 'column' || spec.type === 'bar' || spec.type === 'combo'
  const fill = (key: 'chartArea' | 'plotArea', part: 'fill' | 'border', label: string) => (
    <div className="sc-row">
      <ColorField label={label} value={spec[key][part] ?? (part === 'fill' ? '#ffffff' : '#d9dce1')} onCommit={(color) => update({ [key]: { ...spec[key], [part]: color } })} />
      <span>{label}</span>
      {spec[key][part] && <button type="button" className="sc-link" onClick={() => update({ [key]: { ...spec[key], [part]: null } })}>Reset</button>}
    </div>
  )
  // A palette picked here replaces the palette of the chart's style (the rest of the style stays).
  const paletteOn = (id: PaletteId) => spec.palette === id && (!spec.style || spec.style.values.palette.join() === PALETTES[id].join())
  const pickPalette = (id: PaletteId) => update((current) => ({
    ...current,
    palette: id,
    ...(current.style ? { style: { ...current.style, values: { ...current.style.values, palette: [...PALETTES[id]] } } } : {}),
  }))
  return (
    <>
      <ChartStyleSection {...props} />
      <Section title="Chart and plot area">
        <div className="sc-checklist">
          {fill('chartArea', 'fill', 'Chart fill')}
          {fill('chartArea', 'border', 'Chart border')}
          {fill('plotArea', 'fill', 'Plot fill')}
          {fill('plotArea', 'border', 'Plot border')}
        </div>
      </Section>
      {bars && (
        <Section title="Bar spacing">
          <Slider label="Gap width" value={spec.options.gapWidth} min={0} max={500} step={10} suffix="%" onChange={(gapWidth) => update(withOptions({ gapWidth }))} />
          <Slider label="Series overlap" value={spec.options.overlap} min={-100} max={100} step={5} suffix="%" onChange={(overlap) => update(withOptions({ overlap }))} />
        </Section>
      )}
      <Section title="Palette">
        <div className="sc-palettes" role="radiogroup" aria-label="Colour palette">
          {palettes.map((id) => (
            <button
              key={id}
              type="button"
              role="radio"
              aria-checked={paletteOn(id)}
              className={`sc-palette${paletteOn(id) ? ' sc-palette--selected' : ''}`}
              onClick={() => pickPalette(id)}
            >
              <span className="sc-palette__name">{PALETTE_LABELS[id]}</span>
              <span className="sc-palette__colors" aria-hidden="true">
                {PALETTES[id].map((color) => <span key={color} style={{ background: color }} />)}
              </span>
            </button>
          ))}
        </div>
        <p className="sc-editor__note">Every palette keeps neighbouring colours distinguishable for colour-blind readers.</p>
      </Section>

      <Section title="Series colours">
        {table.series.length === 0 && <p className="sc-editor__note">No series to colour.</p>}
        <ul className="sc-series">
          {table.series.map((series) => {
            const override = spec.series[String(series.index)] ?? {}
            const name = override.name || series.name
            return (
              <li key={series.index} className="sc-series__item sc-series__item--color">
                <ColorField label={`Colour of ${name}`} value={seriesColor(spec, series.index)} onCommit={(color) => update(withSeries(series.index, { color }))} />
                <span className="sc-series__name">{name}</span>
                {override.color && (
                  <button type="button" className="sc-link" onClick={() => update(withSeries(series.index, { color: undefined }))}>
                    Reset
                  </button>
                )}
              </li>
            )
          })}
        </ul>
        {(spec.type === 'line' || spec.type === 'area' || spec.type === 'combo') && table.series.length > 0 && (
          <Checkbox
            label="Smooth lines"
            checked={table.series.every((series) => spec.series[String(series.index)]?.smooth === true)}
            onChange={(smooth) => update((current) => table.series.reduce((next, series) => withSeries(series.index, { smooth: smooth || undefined })(next), current))}
          />
        )}
      </Section>
    </>
  )
}
