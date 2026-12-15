/**
 * The Sparklines side panel. With no sparkline in the selection it is Excel's
 * Create Sparklines dialog (type, data range, location range); on a sparkline
 * cell it is the Sparkline tab (type, show, colours, axis, group/ungroup,
 * clear). Every change is one undoable step through the service.
 */
import { useEffect, useState, useSyncExternalStore } from 'react'
import { Checkbox, ColorField, NumberField, Section, Select, Slider, TextField } from '../editor/fields'
import type { CellRange } from '../model'
import { formatSourceRef, parseSourceRef } from '../ranges'
import { type AxisRule, type EmptyCells, SPARKLINE_TYPE_LABELS, type SparklineColors, type SparklineGroup, type SparklineType } from './model'
import { getSparklineService } from './render'
import '../editor/editor.css'

const noop = () => () => {}
const TYPES: SparklineType[] = ['line', 'column', 'winloss']

/** Where Insert > Sparklines starts: the panel's initial type and data range. */
export const insertDefaults: { type: SparklineType; nonce: number } = { type: 'line', nonce: 0 }

function useSelectionVersion(): number {
  const [version, setVersion] = useState(0)
  useEffect(() => getSparklineService()?.onSelection(() => setVersion((v) => v + 1)), [])
  return version
}

export function SparklinePanel() {
  const service = getSparklineService()
  useSyncExternalStore(service?.subscribe ?? noop, service?.getVersion ?? (() => 0))
  useSelectionVersion()
  const context = service?.activeContext() ?? null
  if (!service || !context) return <div className="sc-editor"><p className="sc-editor__empty">Open a workbook to add sparklines.</p></div>
  const group = service.groupIn(context.unitId, context.sheetId, context.range)
  return (
    <div className="sc-editor" onKeyDown={(event) => event.stopPropagation()}>
      {group ? <EditGroup key={group.id} group={group} context={context} /> : <CreateSparklines context={context} />}
    </div>
  )
}

interface Context {
  unitId: string
  sheetId: string
  range: CellRange
}

const sheetName = (unitId: string, sheetId: string) => getSparklineService()?.sheetName(unitId, sheetId) ?? null
const sheetIdByName = (unitId: string, name: string) => getSparklineService()?.sheetIdByName(unitId, name) ?? null

/** Excel's suggestion: the column just right of the data, one sparkline per row. */
export function suggestLocation(data: CellRange): CellRange {
  const rows = data.endRow - data.startRow + 1
  const columns = data.endColumn - data.startColumn + 1
  if (rows === 1 && columns > 1) return { startRow: data.startRow, endRow: data.startRow, startColumn: data.endColumn + 1, endColumn: data.endColumn + 1 }
  if (columns === 1 && rows > 1) return { startRow: data.endRow + 1, endRow: data.endRow + 1, startColumn: data.startColumn, endColumn: data.startColumn }
  return { startRow: data.startRow, endRow: data.endRow, startColumn: data.endColumn + 1, endColumn: data.endColumn + 1 }
}

function CreateSparklines({ context }: { context: Context }) {
  const service = getSparklineService()!
  const [type, setType] = useState<SparklineType>(insertDefaults.type)
  const own = sheetName(context.unitId, context.sheetId)
  const [data, setData] = useState(() => formatSourceRef(null, context.range))
  const [location, setLocation] = useState(() => formatSourceRef(null, suggestLocation(context.range)))
  const [error, setError] = useState<string | null>(null)
  useEffect(() => setType(insertDefaults.type), [insertDefaults.nonce])

  const create = () => {
    const dataRef = parseSourceRef(data)
    const locationRef = parseSourceRef(location)
    if (!dataRef) return setError('Data range: enter a range such as B2:M10.')
    if (!locationRef) return setError('Location range: enter cells such as N2:N10.')
    const dataSheetId = dataRef.sheet ? sheetIdByName(context.unitId, dataRef.sheet) : context.sheetId
    if (!dataSheetId) return setError(`There is no sheet called ${dataRef.sheet}.`)
    if (locationRef.sheet && sheetIdByName(context.unitId, locationRef.sheet) !== context.sheetId) {
      return setError(`The location must be on this sheet (${own ?? 'the active sheet'}).`)
    }
    const result = service.insert({ unitId: context.unitId, type, dataSheetId, data: dataRef.range, sheetId: context.sheetId, location: locationRef.range })
    if ('error' in result) return setError(result.error)
    setError(null)
    service.select(locationRef.range)
  }

  return (
    <div className="sc-editor__panel">
      <Section title="Create sparklines">
        <Select<SparklineType> label="Type" value={type} options={TYPES.map((t) => ({ value: t, label: SPARKLINE_TYPE_LABELS[t] }))} onChange={setType} />
        <TextField label="Data range" value={data} lazy onCommit={(text) => { setData(text); return true }} hint="One row or column of numbers per sparkline." />
        <TextField label="Location range" value={location} lazy onCommit={(text) => { setLocation(text); return true }} hint="One cell per sparkline, in a single row or column." />
        {error && <p className="sc-editor__error" role="alert">{error}</p>}
        <button type="button" className="sc-button" onClick={create}>Create</button>
      </Section>
      <p className="sc-editor__note">Select a cell with a sparkline to change its style.</p>
    </div>
  )
}

const COLOR_LABELS: Array<[keyof SparklineColors, string]> = [
  ['series', 'Sparkline'], ['negative', 'Negative points'], ['markers', 'Markers'], ['high', 'High point'],
  ['low', 'Low point'], ['first', 'First point'], ['last', 'Last point'], ['axis', 'Axis'],
]

const AXIS_OPTIONS: ReadonlyArray<{ value: AxisRule; label: string }> = [
  { value: 'individual', label: 'Automatic for each sparkline' },
  { value: 'group', label: 'Same for all sparklines' },
  { value: 'custom', label: 'Custom value' },
]

function EditGroup({ group, context }: { group: SparklineGroup; context: Context }) {
  const service = getSparklineService()!
  const update = (change: Partial<SparklineGroup>) => service.updateGroup(context.unitId, context.sheetId, group.id, change)
  const show = (key: 'high' | 'low' | 'negative' | 'first' | 'last' | 'markers' | 'axis', label: string, disabled = false) => (
    <Checkbox label={label} checked={group[key]} disabled={disabled} onChange={(checked) => update({ [key]: checked })} />
  )
  const source = group.sparklines[0]?.source
  const sourceText = source ? formatSourceRef(source.sheetId === context.sheetId ? null : sheetName(context.unitId, source.sheetId), source.range) : ''
  return (
    <>
      <div className="sc-editor__summary">
        {SPARKLINE_TYPE_LABELS[group.type]} sparklines · {group.sparklines.length} in group{sourceText ? ` · first from ${sourceText}` : ''}
      </div>
      <div className="sc-editor__panel">
        <Section title="Type">
          <Select label="Type" value={group.type} options={TYPES.map((t) => ({ value: t, label: SPARKLINE_TYPE_LABELS[t] }))} onChange={(type) => update({ type })} />
        </Section>
        <Section title="Show">
          <div className="sc-checklist">
            {show('high', 'High point')}
            {show('low', 'Low point')}
            {show('negative', 'Negative points')}
            {show('first', 'First point')}
            {show('last', 'Last point')}
            {show('markers', 'Markers', group.type !== 'line')}
            {show('axis', 'Horizontal axis')}
          </div>
        </Section>
        <Section title="Colours">
          <div className="sc-checklist">
            {COLOR_LABELS.map(([key, label]) => (
              <div key={key} className="sc-row">
                <ColorField label={`${label} colour`} value={group.colors[key]} onCommit={(color) => update({ colors: { ...group.colors, [key]: color } })} />
                <span>{label}</span>
              </div>
            ))}
          </div>
          {group.type === 'line' && (
            <Slider label="Line weight" value={group.lineWeight} min={0.25} max={4} step={0.25} suffix=" pt" onChange={(lineWeight) => update({ lineWeight })} />
          )}
        </Section>
        <Section title="Vertical axis">
          <Select label="Minimum" value={group.minAxis} options={AXIS_OPTIONS} onChange={(minAxis) => update({ minAxis })} />
          {group.minAxis === 'custom' && <NumberField label="Minimum value" value={group.manualMin} placeholder="0" onCommit={(manualMin) => update({ manualMin })} />}
          <Select label="Maximum" value={group.maxAxis} options={AXIS_OPTIONS} onChange={(maxAxis) => update({ maxAxis })} />
          {group.maxAxis === 'custom' && <NumberField label="Maximum value" value={group.manualMax} placeholder="0" onCommit={(manualMax) => update({ manualMax })} />}
          <Checkbox label="Plot data right-to-left" checked={group.rightToLeft} onChange={(rightToLeft) => update({ rightToLeft })} />
        </Section>
        <Section title="Horizontal axis">
          <TextField
            label="Date range"
            value={group.dateAxis ? formatSourceRef(group.dateAxis.sheetId === context.sheetId ? null : sheetName(context.unitId, group.dateAxis.sheetId), group.dateAxis.range) : ''}
            lazy
            hint="Dates that space the points (Excel's Date Axis Type); empty spaces them evenly."
            onCommit={(text) => {
              if (!text.trim()) {
                update({ dateAxis: null })
                return true
              }
              const ref = parseSourceRef(text)
              const sheetId = ref ? (ref.sheet ? sheetIdByName(context.unitId, ref.sheet) : context.sheetId) : null
              if (!ref || !sheetId) return false
              update({ dateAxis: { sheetId, range: ref.range } })
              return true
            }}
          />
        </Section>
        <Section title="Hidden and empty cells">
          <Select<EmptyCells>
            label="Show empty cells as"
            value={group.emptyCells}
            options={[{ value: 'gap', label: 'Gaps' }, { value: 'zero', label: 'Zero' }, { value: 'span', label: 'Connect data points with line' }]}
            onChange={(emptyCells) => update({ emptyCells })}
          />
          <Checkbox label="Show data in hidden rows and columns" checked={group.displayHidden} onChange={(displayHidden) => update({ displayHidden })} />
        </Section>
        <Section title="Group">
          <div className="sc-row">
            <button type="button" className="sc-button" onClick={() => service.group(context.unitId, context.sheetId, context.range)}>Group</button>
            <button type="button" className="sc-button" onClick={() => service.ungroup(context.unitId, context.sheetId, context.range)}>Ungroup</button>
          </div>
          <div className="sc-row">
            <button type="button" className="sc-button" onClick={() => service.clear(context.unitId, context.sheetId, context.range)}>Clear selected</button>
            <button type="button" className="sc-button" onClick={() => service.clearGroups(context.unitId, context.sheetId, context.range)}>Clear groups</button>
          </div>
        </Section>
      </div>
    </>
  )
}
