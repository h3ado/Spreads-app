import { useMemo, useState } from 'react'
import { rectName } from '../shared/cells'
import { defaultRange } from '../shared/context'
import { activeTarget, notify, readGrid, ToolError } from '../shared/sheet'
import { Check, CheckList, columnLabels, DialogForm, type DialogProps, Field, parsedRect, RangeField, rangeProblem, Select } from '../shared/ui'
import { addSubtotals, removeSubtotals } from './command'
import { SUBTOTAL_FUNCTIONS, type SubtotalFunction } from './logic'

export function SubtotalDialog({ context, close }: DialogProps) {
  const initial = useMemo(() => defaultRange(context), [context])
  const [range, setRange] = useState(initial ? rectName(initial.rect) : '')
  const rect = parsedRect(range)
  const target = activeTarget(context.engine)
  const grid = useMemo(() => (rect && target ? readGrid(target.sheet, { ...rect, endRow: Math.min(rect.endRow, rect.startRow + 1) }) : []), [range])
  const labels = rect ? columnLabels(grid[0], rect, true) : []

  const [groupBy, setGroupBy] = useState(0)
  const [fn, setFn] = useState<SubtotalFunction>('sum')
  // Excel pre-selects the last column; here every numeric column after the first is a better guess only when there is one.
  const [columns, setColumns] = useState<number[] | null>(null)
  const numeric = labels.map((_, i) => i).filter((i) => typeof grid[1]?.[i] === 'number')
  const selected = (columns ?? (numeric.length ? [numeric[numeric.length - 1]] : labels.length ? [labels.length - 1] : [])).filter((i) => i < labels.length)
  const [replace, setReplace] = useState(true)
  const [pageBreaks, setPageBreaks] = useState(false)
  const [summaryBelow, setSummaryBelow] = useState(true)
  const [askSort, setAskSort] = useState(false)
  const [sortFirst, setSortFirst] = useState(true)

  const problem = rangeProblem(range, 'the list', { allowSheet: false }) ?? (selected.length ? null : 'Choose at least one column to subtotal.')

  const submit = async () => {
    const outcome = await addSubtotals(context, {
      range, groupBy: Math.min(groupBy, labels.length - 1), function: fn, columns: selected, replace, pageBreaks, summaryBelow,
      ...(askSort ? { sortFirst } : {}),
    })
    if (outcome.needsSort) {
      setAskSort(true)
      return false
    }
    notify(context.engine, `Added subtotals for ${outcome.groups} group${outcome.groups === 1 ? '' : 's'}.`, 'success')
  }

  const removeAll = async () => {
    try {
      const outcome = await removeSubtotals(context, range)
      notify(context.engine, `Removed ${outcome.removed} subtotal row${outcome.removed === 1 ? '' : 's'}.`, 'success')
      close()
    } catch (error) {
      notify(context.engine, error instanceof ToolError ? error.message : String(error), 'error')
    }
  }

  return (
    <DialogForm
      submitLabel="OK"
      onSubmit={submit}
      onCancel={close}
      problem={problem}
      extra={<button type="button" className="st-button" onClick={() => void removeAll()}>Remove All</button>}
    >
      <RangeField label="List (first row is the headings)" value={range} onChange={(value) => (setRange(value), setColumns(null), setAskSort(false))} context={context} />
      <div className="st-row">
        <Field label="At each change in">
          {(id) => <Select id={id} value={Math.min(groupBy, Math.max(0, labels.length - 1))} onChange={(value) => (setGroupBy(value), setAskSort(false))} options={labels.map((label, i) => ({ value: i, label }))} />}
        </Field>
        <Field label="Use function">
          {(id) => <Select id={id} value={fn} onChange={setFn} options={SUBTOTAL_FUNCTIONS.map((f) => ({ value: f.id, label: f.label }))} />}
        </Field>
      </div>
      <CheckList legend="Add subtotal to" labels={labels} selected={selected} onChange={setColumns} />
      <Check label="Replace current subtotals" checked={replace} onChange={setReplace} />
      <Check label="Page break between groups (saved with the sheet; printing is not available yet)" checked={pageBreaks} onChange={setPageBreaks} />
      <Check label="Summary below data" checked={summaryBelow} onChange={setSummaryBelow} />
      {askSort && (
        <div className="st-note" role="status">
          The values in “{labels[groupBy] ?? ''}” are not sorted, so the same value would get several subtotals.
          <Check label="Sort the list by this column first" checked={sortFirst} onChange={setSortFirst} />
          Press OK again to continue.
        </div>
      )}
    </DialogForm>
  )
}
