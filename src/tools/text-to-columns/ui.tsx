import { type MouseEvent, useMemo, useState } from 'react'
import { type DateOrder, type Raw, rectName, textOf } from '../shared/cells'
import { activeTarget, notify, rawOf } from '../shared/sheet'
import { Check, DialogForm, type DialogProps, Field, parsedRect, RangeField, rangeProblem, Select } from '../shared/ui'
import { sourceColumn, splitTextToColumns } from './command'
import { type ColumnType, fieldCount, guessBreaks, guessDelimiter, type SplitOptions, splitLine } from './logic'

const PREVIEW_ROWS = 8
type TypeKey = 'general' | 'text' | 'MDY' | 'DMY' | 'YMD' | 'skip'

const TYPE_OPTIONS: Array<{ value: TypeKey; label: string }> = [
  { value: 'general', label: 'General' },
  { value: 'text', label: 'Text' },
  { value: 'MDY', label: 'Date: MDY' },
  { value: 'DMY', label: 'Date: DMY' },
  { value: 'YMD', label: 'Date: YMD' },
  { value: 'skip', label: 'Skip column' },
]

function columnType(key: TypeKey): ColumnType {
  if (key === 'general' || key === 'text' || key === 'skip') return { kind: key }
  return { kind: 'date', order: key as DateOrder }
}

export function TextToColumnsDialog({ context, close }: DialogProps) {
  const initial = useMemo(() => {
    try {
      return sourceColumn(context)
    } catch {
      return null
    }
  }, [context])
  const [range, setRange] = useState(initial ? rectName(initial.rect) : '')
  const rect = parsedRect(range)
  const target = activeTarget(context.engine)
  const sample = useMemo(() => {
    const values: Raw[] = []
    if (rect && target) for (let r = rect.startRow; r <= Math.min(rect.endRow, rect.startRow + 49); r++) values.push(rawOf(target.sheet.getCellRaw(r, rect.startColumn)))
    return values
    // Re-read when the typed range changes.
  }, [range])

  const [mode, setMode] = useState<'delimited' | 'fixed'>('delimited')
  const guessed = useMemo(() => guessDelimiter(sample), [sample])
  const [delimiters, setDelimiters] = useState<Record<string, boolean>>({ '\t': guessed === '\t', ',': guessed === ',', ';': guessed === ';', ' ': guessed === ' ' })
  const [custom, setCustom] = useState('')
  const [useCustom, setUseCustom] = useState(false)
  const [consecutive, setConsecutive] = useState(guessed === ' ')
  const [qualifier, setQualifier] = useState<'"' | "'" | 'none'>('"')
  const [breaks, setBreaks] = useState<number[]>(() => guessBreaks(sample))
  const [types, setTypes] = useState<TypeKey[]>([])
  const [destination, setDestination] = useState(initial ? rectName({ ...initial.rect, endRow: initial.rect.startRow }) : '')
  const [warning, setWarning] = useState<number | null>(null)

  const options: SplitOptions = mode === 'fixed'
    ? { mode, breaks, types: types.map(columnType) }
    : {
        mode,
        delimiters: [...Object.keys(delimiters).filter((d) => delimiters[d]), ...(useCustom && custom ? [custom] : [])],
        consecutiveAsOne: consecutive,
        qualifier: qualifier === 'none' ? null : qualifier,
        types: types.map(columnType),
      }
  const fields = fieldCount(sample, options)
  const preview = sample.slice(0, PREVIEW_ROWS)
  const setType = (index: number, key: TypeKey) => {
    const next = Array.from({ length: Math.max(fields, index + 1) }, (_, i) => types[i] ?? 'general')
    next[index] = key
    setTypes(next)
    setWarning(null)
  }

  const problem = rangeProblem(range, 'the column of text', { allowSheet: false })
    ?? (rect && rect.startColumn !== rect.endColumn ? 'Select a single column: Text to Columns splits one column at a time.' : null)
    ?? rangeProblem(destination, 'the destination cell', { allowSheet: false })
    ?? (mode === 'delimited' && !(options as { delimiters: string[] }).delimiters.length ? 'Choose at least one delimiter.' : null)
    ?? (mode === 'fixed' && !breaks.length ? 'Click the ruler to add at least one column break.' : null)

  const submit = async () => {
    const outcome = await splitTextToColumns(context, { range, options, destination, overwrite: warning !== null })
    if (outcome.needsConfirmation) {
      // Excel asks "There's already data here. Do you want to replace it?"; the second press of the button is the yes.
      setWarning(outcome.overwritten)
      return false
    }
    notify(context.engine, `Split ${outcome.rows} row${outcome.rows === 1 ? '' : 's'} into ${outcome.columns} column${outcome.columns === 1 ? '' : 's'}.`, 'success')
  }
  const touch = <T,>(setter: (value: T) => void) => (value: T) => (setter(value), setWarning(null))

  const longest = Math.max(10, ...preview.map((value) => textOf(value).length)) + 4
  const onRulerClick = (event: MouseEvent<HTMLDivElement>) => {
    const inner = event.currentTarget.querySelector<HTMLElement>('.st-ruler__inner')
    if (!inner) return
    const bounds = inner.getBoundingClientRect()
    const charWidth = (bounds.width - 8) / longest
    const position = Math.round((event.clientX - bounds.left - 4) / charWidth)
    if (position <= 0 || position >= longest) return
    touch(setBreaks)(breaks.includes(position) ? breaks.filter((b) => b !== position) : [...breaks, position].sort((a, b) => a - b))
  }
  const scale = Array.from({ length: longest }, (_, i) => (i % 10 === 0 ? String((i / 10) % 10) : i % 5 === 0 ? '+' : '·')).join('')

  return (
    <DialogForm submitLabel={warning === null ? 'Split' : 'Replace cells'} onSubmit={submit} onCancel={close} problem={problem}>
      <RangeField label="Column to split" value={range} onChange={touch(setRange)} context={context} />
      <fieldset className="st-fieldset">
        <legend>Original data type</legend>
        <div className="st-row">
          <label className="st-check"><input type="radio" name="st-ttc-mode" checked={mode === 'delimited'} onChange={() => touch(setMode)('delimited')} /><span>Delimited</span></label>
          <label className="st-check"><input type="radio" name="st-ttc-mode" checked={mode === 'fixed'} onChange={() => touch(setMode)('fixed')} /><span>Fixed width</span></label>
        </div>
      </fieldset>
      {mode === 'delimited' ? (
        <fieldset className="st-fieldset">
          <legend>Delimiters</legend>
          <div className="st-row">
            {([['\t', 'Tab'], [',', 'Comma'], [';', 'Semicolon'], [' ', 'Space']] as const).map(([key, label]) => (
              <Check key={label} label={label} checked={!!delimiters[key]} onChange={(on) => touch(setDelimiters)({ ...delimiters, [key]: on })} />
            ))}
            <Check label="Other:" checked={useCustom} onChange={touch(setUseCustom)} />
            <input className="st-input" style={{ width: 70 }} type="text" aria-label="Custom delimiter" value={custom} onChange={(event) => (touch(setCustom)(event.target.value), setUseCustom(event.target.value !== ''))} />
          </div>
          <Check label="Treat consecutive delimiters as one" checked={consecutive} onChange={touch(setConsecutive)} />
          <Field label="Text qualifier">
            {(id) => <Select id={id} value={qualifier} onChange={touch(setQualifier)} options={[{ value: '"', label: '" (double quote)' }, { value: "'", label: "' (single quote)" }, { value: 'none', label: '{none}' }]} />}
          </Field>
        </fieldset>
      ) : (
        <fieldset className="st-fieldset">
          <legend>Column breaks: click the ruler to add a break, click a break to remove it</legend>
          <div className="st-ruler" onClick={onRulerClick} role="group" aria-label={`Column breaks at ${breaks.join(', ') || 'none'}`}>
            <div className="st-ruler__inner" style={{ width: `${longest}ch` }}>
              <div className="st-ruler__scale">{scale}</div>
              {preview.map((value, i) => <div key={i}>{textOf(value) || ' '}</div>)}
              {breaks.map((position) => <div key={position} className="st-ruler__break" style={{ left: `calc(4px + ${position}ch)` }} />)}
            </div>
          </div>
          <Field label="Break positions (characters from the left, separated by commas)">
            {(id) => (
              <input
                id={id}
                className="st-input"
                type="text"
                value={breaks.join(', ')}
                onChange={(event) => touch(setBreaks)([...new Set(event.target.value.split(/[^0-9]+/).filter(Boolean).map(Number).filter((n) => n > 0))].sort((a, b) => a - b))}
              />
            )}
          </Field>
        </fieldset>
      )}
      <fieldset className="st-fieldset">
        <legend>Preview and column data format</legend>
        <div className="st-preview">
          <table>
            <thead>
              <tr>
                {Array.from({ length: Math.max(fields, 1) }, (_, i) => (
                  <th key={i}>
                    <select aria-label={`Data format of column ${i + 1}`} value={types[i] ?? 'general'} onChange={(event) => setType(i, event.target.value as TypeKey)}>
                      {TYPE_OPTIONS.map((option) => <option key={option.value} value={option.value}>{option.label}</option>)}
                    </select>
                  </th>
                ))}
              </tr>
            </thead>
            <tbody>
              {preview.map((value, r) => {
                const cells = typeof value === 'string' ? splitLine(value, options) : [textOf(value)]
                return <tr key={r}>{Array.from({ length: Math.max(fields, 1) }, (_, i) => <td key={i} style={types[i] === 'skip' ? { opacity: 0.35 } : undefined}>{cells[i] ?? ''}</td>)}</tr>
              })}
            </tbody>
          </table>
        </div>
      </fieldset>
      <RangeField label="Destination" value={destination} onChange={touch(setDestination)} context={context} />
      {warning !== null && (
        <div className="st-note" role="status">
          {warning} cell{warning === 1 ? '' : 's'} to the right already contain{warning === 1 ? 's' : ''} data. Press “Replace cells” to overwrite {warning === 1 ? 'it' : 'them'}, or change the destination.
        </div>
      )}
    </DialogForm>
  )
}
