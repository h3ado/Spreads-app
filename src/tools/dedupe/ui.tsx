import { useMemo, useState } from 'react'
import { rectName } from '../shared/cells'
import { defaultRange } from '../shared/context'
import { activeTarget, guessHeaders, notify, readGrid } from '../shared/sheet'
import { Check, CheckList, columnLabels, DialogForm, type DialogProps, parsedRect, RangeField, rangeProblem } from '../shared/ui'
import { removeDuplicateRows } from './command'

export function RemoveDuplicatesDialog({ context, close }: DialogProps) {
  const initial = useMemo(() => defaultRange(context), [context])
  const [range, setRange] = useState(initial ? rectName(initial.rect) : '')
  const [hasHeaders, setHasHeaders] = useState(() => (initial ? guessHeaders(initial.target, initial.rect) : false))
  const [caseSensitive, setCaseSensitive] = useState(false)
  const [trim, setTrim] = useState(false)
  /** `null` means "all columns", which stays true when the range is edited. */
  const [columns, setColumns] = useState<number[] | null>(null)

  const rect = parsedRect(range)
  const target = activeTarget(context.engine)
  const labels = useMemo(() => {
    if (!rect || !target) return []
    const headers = readGrid(target.sheet, { ...rect, endRow: rect.startRow })[0]
    return columnLabels(headers, rect, hasHeaders)
    // The range text identifies the rectangle; the sheet is read afresh whenever it changes.
  }, [range, hasHeaders])
  const selected = (columns ?? labels.map((_, i) => i)).filter((i) => i < labels.length)
  const problem = rangeProblem(range, 'the range to clean', { allowSheet: false }) ?? (selected.length ? null : 'Choose at least one column to compare.')

  const submit = async () => {
    const outcome = await removeDuplicateRows(context, { range, columns: selected, hasHeaders, caseSensitive, trim })
    notify(context.engine, outcome.message, outcome.removed ? 'success' : 'info')
  }

  return (
    <DialogForm submitLabel="Remove duplicates" onSubmit={submit} onCancel={close} problem={problem}>
      <RangeField label="Range" value={range} onChange={(value) => (setRange(value), setColumns(null))} context={context} />
      <Check label="My data has headers" checked={hasHeaders} onChange={setHasHeaders} />
      <CheckList legend="Rows are duplicates when these columns match" labels={labels} selected={selected} onChange={setColumns} />
      <Check label="Case sensitive (Excel ignores case)" checked={caseSensitive} onChange={setCaseSensitive} />
      <Check label="Ignore leading and trailing spaces" checked={trim} onChange={setTrim} />
    </DialogForm>
  )
}
