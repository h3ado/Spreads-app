/**
 * Error Checking: the dialog that walks the sheet's issues one at a time, and
 * the options (which rules are on, reset of ignored errors).
 */
import { useEffect, useState } from 'react'
import { getController } from '../current'
import { RULE_LABELS, RULE_ORDER } from '../errors/rules'
import { Button, Buttons, Check, DialogForm, useUpdates } from './common'

export function ErrorCheckingDialog() {
  const controller = getController()
  useUpdates(controller?.errors.changed.subscribe ?? (() => () => {}))
  const [help, setHelp] = useState(false)
  const errors = controller?.errors
  const issue = errors?.currentIssue() ?? null
  const issueKey = issue ? `${issue.sheetId}!${issue.row},${issue.column}` : ''
  useEffect(() => {
    // Help is per issue, unless the dialog was opened by asking for help on one.
    if (errors?.helpRequested) {
      errors.helpRequested = false
      setHelp(true)
    } else setHelp(false)
  }, [issueKey, errors])
  if (!controller || !errors) return null
  const close = () => controller.dialogs.close('error-checking')

  if (!issue) {
    return (
      <DialogForm label="Error Checking" onSubmit={close} onCancel={close}>
        <div className="au-note">
          {errors.options().checking ? 'The error check is complete for the entire sheet.' : 'Background error checking is turned off. Turn it on in the options to check this sheet.'}
        </div>
        <Buttons start={<Button onClick={() => errors.openOptions()}>Options…</Button>}>
          <Button primary submit autoFocus>OK</Button>
        </Buttons>
      </DialogForm>
    )
  }
  return (
    <DialogForm label="Error Checking" onSubmit={() => errors.next()} onCancel={close}>
      <div className="au-issue">
        <div className="au-issue__text">
          <div className="au-issue__where">{issue.formula ? `Error in cell ${issue.label}` : `Cell ${issue.label}`}</div>
          <div className="au-issue__formula" title={issue.formula ?? String(issue.title)}>{issue.formula ?? '(no formula)'}</div>
          <div className="au-issue__title">{issue.title}</div>
          <div className="au-note">{issue.detail}</div>
          {help && (
            <div className="au-help" role="note">
              <strong>{RULE_LABELS[issue.rule]}.</strong>{' '}
              {HELP[issue.rule]}
            </div>
          )}
        </div>
        <div className="au-issue__actions">
          <Button onClick={() => setHelp((shown) => !shown)}>Help on this Error</Button>
          <Button onClick={() => errors.showCalculationSteps()} disabled={!issue.formula}>Show Calculation Steps</Button>
          <Button onClick={() => errors.ignoreCurrent()}>Ignore Error</Button>
          <Button onClick={() => errors.editCurrent()}>Edit in Formula Bar</Button>
        </div>
      </div>
      <Buttons start={<Button onClick={() => errors.openOptions()}>Options…</Button>}>
        <Button onClick={() => errors.previous()}>Previous</Button>
        <Button primary submit autoFocus>Next</Button>
      </Buttons>
    </DialogForm>
  )
}

const HELP: Record<string, string> = {
  errorValue: 'Follow the error back to where it starts with Trace Error, or step through the formula with Show Calculation Steps. If the error is expected, wrap the formula in IFERROR or ignore it.',
  inconsistentFormula: 'Formulas in a row or column usually follow one pattern. Check whether this one was typed over or should really be different; copy the neighbouring formula across to restore the pattern.',
  omittedCells: 'A range next to more numbers often means a row or column was added after the formula was written. Extend the range if those cells belong in it.',
  numberAsText: 'Text does not take part in sums and comparisons the way numbers do. Retype the value without the apostrophe, or convert it with VALUE().',
  unlockedFormula: 'Other cells on this sheet are protected. Add this cell to a protected range if its formula should not be overwritten.',
  emptyReference: 'An empty cell counts as zero in arithmetic. Check that the reference points at the right cell, or that the input has been filled in.',
  twoDigitYear: 'A two-digit year can be read as the wrong century. Enter the date with a four-digit year.',
  inconsistentColumn: 'A calculated column holds one formula for every row. Restore the column formula in this cell, or accept the exception by ignoring it.',
  hardCoded: 'A number typed into a formula is an assumption nobody can see or change from the sheet. Move it to an input cell and refer to that cell. Numbers that are conventions (0, 1, 100, 12, 365, digits to round to, positions) are not reported.',
}

export function ErrorOptionsDialog() {
  const controller = getController()
  useUpdates(controller?.errors.changed.subscribe ?? (() => () => {}))
  if (!controller) return null
  const { errors } = controller
  const { checking, rules } = errors.options()
  const ignored = errors.ignoredCount()
  const close = () => controller.dialogs.close('error-options')
  return (
    <DialogForm label="Error Checking Options" onSubmit={close} onCancel={close}>
      <fieldset className="au-group">
        <legend>Error checking</legend>
        <Check label="Enable background error checking" checked={checking} onChange={(value) => errors.setOptions({ checking: value })} />
        <div className="au-note">Flagged cells show a small green triangle in their corner.</div>
      </fieldset>
      <fieldset className="au-group">
        <legend>Rules</legend>
        {RULE_ORDER.map((rule) => (
          <Check key={rule} label={RULE_LABELS[rule]} checked={rules[rule]} disabled={!checking} onChange={(value) => errors.setOptions({ rules: { [rule]: value } })} />
        ))}
      </fieldset>
      <Buttons start={(
        <Button onClick={() => errors.resetIgnored()} disabled={!ignored} title="Show the indicators again on cells where Ignore Error was chosen">
          Reset Ignored Errors{ignored ? ` (${ignored})` : ''}
        </Button>
      )}
      >
        <Button primary submit autoFocus>Close</Button>
      </Buttons>
    </DialogForm>
  )
}
