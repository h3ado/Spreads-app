/** Go To Special: Excel's list of choices, with the sub-options that belong to some of them. */
import { useState } from 'react'
import { getController } from '../current'
import type { GoToKind } from '../gotospecial/controller'
import type { ValueTypes } from '../gotospecial/logic'
import { Button, Buttons, Check, DialogForm, ErrorText, Radio } from './common'

const LEFT: Array<{ id: GoToKind; label: string }> = [
  { id: 'constants', label: 'Constants' },
  { id: 'formulas', label: 'Formulas' },
  { id: 'blanks', label: 'Blanks' },
  { id: 'currentRegion', label: 'Current region' },
  { id: 'rowDifferences', label: 'Row differences' },
  { id: 'columnDifferences', label: 'Column differences' },
]
const RIGHT: Array<{ id: GoToKind; label: string }> = [
  { id: 'precedents', label: 'Precedents' },
  { id: 'dependents', label: 'Dependents' },
  { id: 'lastCell', label: 'Last cell' },
  { id: 'visibleCells', label: 'Visible cells only' },
  { id: 'conditionalFormats', label: 'Conditional formats' },
  { id: 'dataValidation', label: 'Data validation' },
]

export function GoToSpecialDialog() {
  const controller = getController()
  const [kind, setKind] = useState<GoToKind>('formulas')
  const [types, setTypes] = useState<ValueTypes>({ numbers: true, text: true, logicals: true, errors: true })
  const [allLevels, setAllLevels] = useState(false)
  const [same, setSame] = useState(false)
  const [error, setError] = useState<string | null>(null)
  const [busy, setBusy] = useState(false)
  if (!controller) return null
  const close = () => controller.dialogs.close('go-to-special')
  const go = async () => {
    if ((kind === 'formulas' || kind === 'constants') && !Object.values(types).some(Boolean)) return setError('Choose at least one kind of value.')
    setBusy(true)
    setError(null)
    try {
      const found = await controller.goToSpecial.find({ kind, types, allLevels, same })
      if (!found.length) return setError('No cells were found.')
      await controller.goToSpecial.go({ kind, types, allLevels, same })
      close()
    } finally {
      setBusy(false)
    }
  }
  const typed = kind === 'formulas' || kind === 'constants'
  const traced = kind === 'precedents' || kind === 'dependents'
  const ruled = kind === 'conditionalFormats' || kind === 'dataValidation'
  const option = ({ id, label }: { id: GoToKind; label: string }) => (
    <div key={id}>
      <Radio name="au-special" label={label} checked={kind === id} onChange={() => setKind(id)} />
      {id === 'formulas' && (
        <div className="au-indent">
          {(['numbers', 'text', 'logicals', 'errors'] as const).map((type) => (
            <Check key={type} label={type[0].toUpperCase() + type.slice(1)} checked={types[type]} disabled={!typed} onChange={(value) => setTypes({ ...types, [type]: value })} />
          ))}
        </div>
      )}
      {id === 'dependents' && (
        <div className="au-indent">
          <Radio name="au-special-levels" label="Direct only" checked={!allLevels} disabled={!traced} onChange={() => setAllLevels(false)} />
          <Radio name="au-special-levels" label="All levels" checked={allLevels} disabled={!traced} onChange={() => setAllLevels(true)} />
        </div>
      )}
      {id === 'dataValidation' && (
        <div className="au-indent">
          <Radio name="au-special-same" label="All" checked={!same} disabled={!ruled} onChange={() => setSame(false)} />
          <Radio name="au-special-same" label="Same as the active cell" checked={same} disabled={!ruled} onChange={() => setSame(true)} />
        </div>
      )}
    </div>
  )
  return (
    <DialogForm label="Go To Special" onSubmit={() => void go()} onCancel={close}>
      <fieldset className="au-group">
        <legend>Select</legend>
        <div className="au-columns">
          <div>{LEFT.map(option)}</div>
          <div>{RIGHT.map(option)}</div>
        </div>
      </fieldset>
      <div className="au-hint">With one cell selected the whole sheet is searched; otherwise only the selection.</div>
      <ErrorText>{error}</ErrorText>
      <Buttons>
        <Button primary submit disabled={busy}>OK</Button>
        <Button onClick={close}>Cancel</Button>
      </Buttons>
    </DialogForm>
  )
}
