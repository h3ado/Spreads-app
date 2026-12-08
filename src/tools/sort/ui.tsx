import { useMemo, useState } from 'react'
import { columnName, rectName } from '../shared/cells'
import { defaultRange } from '../shared/context'
import { activeTarget, guessHeaders, notify, readGrid, type Target } from '../shared/sheet'
import { Check, columnLabels, DialogForm, type DialogProps, Field, parsedRect, RangeField, rangeProblem, Select } from '../shared/ui'
import { saveCustomLists, sortRange } from './command'
import { BUILT_IN_LISTS, normalizeColor, parseList, type SortLevel } from './logic'

interface LevelState {
  index: number
  on: 'value' | 'fill' | 'font'
  /** `asc`, `desc`, or `list:<n>` / `list-desc:<n>` for a custom list. */
  order: string
  color: string
  position: 'top' | 'bottom'
}

const NO_COLOR = 'none'
const newLevel = (index = 0): LevelState => ({ index, on: 'value', order: 'asc', color: NO_COLOR, position: 'top' })

/** The distinct fill or font colours used in one key column (or row), so the user picks from what is there. */
function colorsIn(target: Target, cells: Array<[number, number]>, kind: 'fill' | 'font'): string[] {
  const found = new Set<string>()
  const styles = target.workbook.getStyles()
  for (const [row, column] of cells.slice(0, 5000)) {
    const style = styles.getStyleByCell(target.sheet.getCellRaw(row, column))
    const color = normalizeColor((kind === 'fill' ? style?.bg?.rgb : style?.cl?.rgb) ?? null)
    if (color) found.add(color)
  }
  return [...found]
}

export function SortDialog({ context, close }: DialogProps) {
  const initial = useMemo(() => defaultRange(context), [context])
  const [range, setRange] = useState(initial ? rectName(initial.rect) : '')
  const [hasHeaders, setHasHeaders] = useState(() => (initial ? guessHeaders(initial.target, initial.rect) : false))
  const [orientation, setOrientation] = useState<'rows' | 'columns'>('rows')
  const [caseSensitive, setCaseSensitive] = useState(false)
  const [levels, setLevels] = useState<LevelState[]>([newLevel()])
  const target = activeTarget(context.engine)
  const [customLists, setCustomLists] = useState<string[][]>(() => (target ? context.state.customLists(target.unitId) : []))
  const [draft, setDraft] = useState('')
  const lists = [...BUILT_IN_LISTS, ...customLists]

  const rect = parsedRect(range)
  const byColumns = orientation === 'columns'
  const keyLabels = useMemo(() => {
    if (!rect || !target) return []
    if (byColumns) return Array.from({ length: rect.endRow - rect.startRow + 1 }, (_, i) => `Row ${rect.startRow + i + 1}`)
    return columnLabels(readGrid(target.sheet, { ...rect, endRow: rect.startRow })[0], rect, hasHeaders)
  }, [range, hasHeaders, byColumns])

  const update = (i: number, change: Partial<LevelState>) => setLevels(levels.map((level, n) => (n === i ? { ...level, ...change } : level)))
  const keyCells = (index: number): Array<[number, number]> => {
    if (!rect) return []
    const cells: Array<[number, number]> = []
    if (byColumns) for (let c = rect.startColumn; c <= rect.endColumn; c++) cells.push([rect.startRow + index, c])
    else for (let r = rect.startRow + (hasHeaders ? 1 : 0); r <= rect.endRow; r++) cells.push([r, rect.startColumn + index])
    return cells
  }

  const problem = rangeProblem(range, 'the range to sort', { allowSheet: false })
    ?? (levels.some((level) => level.index >= keyLabels.length) ? 'A sort level refers to a column outside the range.' : null)

  const submit = async () => {
    const request: SortLevel[] = levels.map((level) => {
      if (level.on !== 'value') return { on: level.on, index: level.index, color: level.color === NO_COLOR ? null : level.color, position: level.position }
      const custom = /^list(-desc)?:(\d+)$/.exec(level.order)
      if (custom) return { on: 'list', index: level.index, list: lists[Number(custom[2])] ?? [], order: custom[1] ? 'desc' : 'asc' }
      return { on: 'value', index: level.index, order: level.order === 'desc' ? 'desc' : 'asc' }
    })
    const outcome = await sortRange(context, { range, orientation, hasHeaders, levels: request, caseSensitive })
    notify(context.engine, outcome.moved ? `Sorted: ${outcome.moved} ${byColumns ? 'column' : 'row'}${outcome.moved === 1 ? '' : 's'} moved.` : 'The range was already in that order.', outcome.moved ? 'success' : 'info')
  }

  const addList = async () => {
    const items = parseList(draft)
    if (items.length < 2) return
    const next = [...customLists, items]
    await saveCustomLists(context, next)
    setCustomLists(next)
    setDraft('')
  }
  const removeList = async (index: number) => {
    const next = customLists.filter((_, i) => i !== index)
    await saveCustomLists(context, next)
    setCustomLists(next)
    // Levels pointing at a list after the removed one would silently change meaning; reset those to A to Z.
    setLevels(levels.map((level) => (level.order.startsWith('list') ? { ...level, order: 'asc' } : level)))
  }

  const orderOptions = [
    { value: 'asc', label: 'A to Z / smallest first' },
    { value: 'desc', label: 'Z to A / largest first' },
    ...lists.flatMap((list, i) => {
      const name = `${list.slice(0, 3).join(', ')}${list.length > 3 ? '…' : ''}`
      return [{ value: `list:${i}`, label: `Custom list: ${name}` }, { value: `list-desc:${i}`, label: `Custom list, reversed: ${name}` }]
    }),
  ]

  return (
    <DialogForm submitLabel="Sort" onSubmit={submit} onCancel={close} problem={problem}>
      <RangeField label="Range" value={range} onChange={setRange} context={context} />
      <div className="st-row">
        <Check label="My data has headers" checked={hasHeaders && !byColumns} disabled={byColumns} onChange={setHasHeaders} />
        <Check label="Case sensitive" checked={caseSensitive} onChange={setCaseSensitive} />
      </div>
      <fieldset className="st-fieldset">
        <legend>Orientation</legend>
        <div className="st-row">
          <label className="st-check"><input type="radio" name="st-sort-orientation" checked={!byColumns} onChange={() => setOrientation('rows')} /><span>Sort top to bottom</span></label>
          <label className="st-check"><input type="radio" name="st-sort-orientation" checked={byColumns} onChange={() => setOrientation('columns')} /><span>Sort left to right</span></label>
        </div>
      </fieldset>
      <fieldset className="st-fieldset">
        <legend>Levels (the first has priority)</legend>
        {levels.map((level, i) => {
          const colors = level.on === 'value' || !target ? [] : colorsIn(target, keyCells(level.index), level.on)
          return (
            <div className="st-level" key={i}>
              <Select
                value={Math.min(level.index, Math.max(0, keyLabels.length - 1))}
                onChange={(index) => update(i, { index })}
                options={keyLabels.map((label, n) => ({ value: n, label: `${i === 0 ? 'Sort by' : 'Then by'} ${label}` }))}
              />
              <Select
                value={level.on}
                onChange={(on) => update(i, { on, color: NO_COLOR })}
                options={[{ value: 'value', label: 'Cell values' }, { value: 'fill', label: 'Cell colour' }, { value: 'font', label: 'Font colour' }]}
              />
              {level.on === 'value' ? (
                <Select value={level.order} onChange={(order) => update(i, { order })} options={orderOptions} />
              ) : (
                <div className="st-row" style={{ gap: 4, flexWrap: 'nowrap' }}>
                  <span className="st-swatch" style={{ background: level.color === NO_COLOR ? 'transparent' : level.color }} aria-hidden="true" />
                  <Select
                    value={level.color}
                    onChange={(color) => update(i, { color })}
                    options={[{ value: NO_COLOR, label: level.on === 'fill' ? 'No fill' : 'Automatic' }, ...colors.map((color) => ({ value: color, label: color }))]}
                  />
                  <Select value={level.position} onChange={(position) => update(i, { position })} options={[{ value: 'top', label: 'On top' }, { value: 'bottom', label: 'On bottom' }]} />
                </div>
              )}
              <button type="button" className="st-button st-button--small" disabled={levels.length === 1} onClick={() => setLevels(levels.filter((_, n) => n !== i))} aria-label={`Remove level ${i + 1}`}>Remove</button>
            </div>
          )
        })}
        <div><button type="button" className="st-button st-button--small" onClick={() => setLevels([...levels, newLevel()])}>Add level</button></div>
      </fieldset>
      <fieldset className="st-fieldset">
        <legend>Custom lists (saved in this workbook)</legend>
        {customLists.map((list, i) => (
          <div className="st-row" key={i}>
            <span style={{ flex: 1 }}>{list.join(', ')}</span>
            <button type="button" className="st-link" onClick={() => void removeList(i)}>Delete</button>
          </div>
        ))}
        <Field label="New list: items in order, separated by commas or new lines">
          {(id) => <textarea id={id} className="st-input" rows={2} value={draft} onChange={(event) => setDraft(event.target.value)} placeholder="Low, Medium, High" />}
        </Field>
        <div><button type="button" className="st-button st-button--small" disabled={parseList(draft).length < 2} onClick={() => void addList()}>Save list</button></div>
      </fieldset>
      {rect && <div className="st-note">Sorting {byColumns ? `columns ${columnName(rect.startColumn)} to ${columnName(rect.endColumn)}` : `rows ${rect.startRow + (hasHeaders ? 2 : 1)} to ${rect.endRow + 1}`}. Empty cells always go last.</div>}
    </DialogForm>
  )
}
