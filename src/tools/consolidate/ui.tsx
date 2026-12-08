import { useState } from 'react'
import { parseRect, quoteSheet, rectName } from '../shared/cells'
import { activeTarget, notify, selectionOf } from '../shared/sheet'
import { Check, DialogForm, type DialogProps, Field, RangeField, rangeProblem, Select } from '../shared/ui'
import { consolidateRanges } from './command'
import { CONSOLIDATE_FUNCTIONS, type ConsolidateFunction } from './logic'

export function ConsolidateDialog({ context, close }: DialogProps) {
  const [fn, setFn] = useState<ConsolidateFunction>('sum')
  const [sources, setSources] = useState('')
  const [topRow, setTopRow] = useState(false)
  const [leftColumn, setLeftColumn] = useState(false)
  const [links, setLinks] = useState(false)
  const [destination, setDestination] = useState(() => {
    const selection = selectionOf(context.engine)
    return selection ? rectName({ ...selection, endRow: selection.startRow, endColumn: selection.startColumn }) : ''
  })

  const list = sources.split('\n').map((line) => line.trim()).filter((line) => line !== '')
  const invalid = list.find((line) => !parseRect(line))
  const problem = (!list.length ? 'Add at least one range to consolidate.' : null)
    ?? (invalid ? `"${invalid}" is not a valid range. Use a reference such as Sheet1!A1:C9.` : null)
    ?? rangeProblem(destination, 'the destination cell', { allowSheet: false })

  const addSelection = () => {
    const selection = selectionOf(context.engine)
    const target = activeTarget(context.engine)
    if (!selection || !target) return
    const reference = `${quoteSheet(target.sheet.getName())}!${rectName(selection)}`
    if (!list.includes(reference)) setSources([...list, reference].join('\n'))
  }

  const submit = async () => {
    const outcome = await consolidateRanges(context, { sources: list, function: fn, topRow, leftColumn, destination, links })
    notify(context.engine, `Consolidated ${list.length} range${list.length === 1 ? '' : 's'} into ${outcome.rows} row${outcome.rows === 1 ? '' : 's'}.`, 'success')
  }

  return (
    <DialogForm submitLabel="OK" onSubmit={submit} onCancel={close} problem={problem}>
      <Field label="Function">
        {(id) => <Select id={id} value={fn} onChange={setFn} options={CONSOLIDATE_FUNCTIONS.map((f) => ({ value: f.id, label: f.label }))} />}
      </Field>
      <Field label="References (one range per line; they may be on different sheets)">
        {(id) => (
          <textarea id={id} className="st-input" rows={4} spellCheck={false} value={sources} onChange={(event) => setSources(event.target.value)} placeholder={'Sheet1!A1:C9\nSheet2!A1:C9'} />
        )}
      </Field>
      <div className="st-row">
        <button type="button" className="st-button st-button--small" onClick={addSelection}>Add the selected range</button>
        <span className="st-note">Select a range on any sheet, then press this.</span>
      </div>
      <fieldset className="st-fieldset">
        <legend>Use labels in</legend>
        <Check label="Top row" checked={topRow} onChange={setTopRow} />
        <Check label="Left column" checked={leftColumn} onChange={setLeftColumn} />
      </fieldset>
      <RangeField label="Destination (top-left cell, on the sheet in view)" value={destination} onChange={setDestination} context={context} />
      <Check label="Create links to source data" checked={links} onChange={setLinks} />
    </DialogForm>
  )
}
