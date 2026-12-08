import { useMemo, useState } from 'react'
import { rectName } from '../shared/cells'
import { defaultRange } from '../shared/context'
import { notify, ToolError } from '../shared/sheet'
import { Check, DialogForm, type DialogProps, RangeField, rangeProblem } from '../shared/ui'
import { clearAdvancedFilter, runAdvancedFilter } from './command'

export function AdvancedFilterDialog({ context, close }: DialogProps) {
  const initial = useMemo(() => defaultRange(context), [context])
  const [action, setAction] = useState<'inPlace' | 'copy'>('inPlace')
  const [list, setList] = useState(initial ? rectName(initial.rect) : '')
  const [criteria, setCriteria] = useState('')
  const [copyTo, setCopyTo] = useState('')
  const [unique, setUnique] = useState(false)

  const problem = rangeProblem(list, 'the list range', { allowSheet: false })
    ?? rangeProblem(criteria, 'the criteria range', { optional: true })
    ?? (action === 'copy' ? rangeProblem(copyTo, 'the cell to copy to') : null)
    ?? (!criteria.trim() && !unique ? 'Enter a criteria range, or tick “Unique records only”.' : null)

  const submit = async () => {
    const outcome = await runAdvancedFilter(context, { list, criteria, action, copyTo, unique })
    notify(context.engine, outcome.message, 'success')
  }

  const clear = async () => {
    try {
      const { shown } = await clearAdvancedFilter(context)
      notify(context.engine, shown ? `Showing all rows again (${shown} were hidden).` : 'No advanced filter is applied to this sheet.', 'info')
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
      extra={<button type="button" className="st-button" onClick={() => void clear()}>Clear</button>}
    >
      <fieldset className="st-fieldset">
        <legend>Action</legend>
        <label className="st-check"><input type="radio" name="st-af-action" checked={action === 'inPlace'} onChange={() => setAction('inPlace')} /><span>Filter the list, in place</span></label>
        <label className="st-check"><input type="radio" name="st-af-action" checked={action === 'copy'} onChange={() => setAction('copy')} /><span>Copy to another location</span></label>
      </fieldset>
      <RangeField label="List range (first row is the headings)" value={list} onChange={setList} context={context} />
      <RangeField
        label="Criteria range"
        value={criteria}
        onChange={setCriteria}
        context={context}
        sheetPrefix
        hint="Headings that match the list’s, with conditions below: one row is AND, separate rows are OR. Use > < >= <= <> =, the wildcards * and ?, or a formula under an empty heading."
      />
      {action === 'copy' && (
        <RangeField
          label="Copy to"
          value={copyTo}
          onChange={setCopyTo}
          context={context}
          sheetPrefix
          hint="A cell. If it and the cells to its right already hold some of the list’s headings, only those columns are copied."
        />
      )}
      <Check label="Unique records only" checked={unique} onChange={setUnique} />
    </DialogForm>
  )
}
