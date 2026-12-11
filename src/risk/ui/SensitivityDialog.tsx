/**
 * Data › What-If Analysis › Sensitivity…: an output cell, input cells each with
 * a low and a high (± a percentage of the base, or explicit values), and an
 * optional spider plot. The results go to a new sheet with a tornado chart.
 */
import { useMemo, useState } from 'react'
import type { DialogContext, WhatIfController } from '../../whatif/controller'
import { getController } from '../../whatif/current'
import { cellKey, type CellRef, parseCellList, parseCellRef } from '../../whatif/refs'
import { Button, Buttons, DialogForm, ErrorText, Field, formatNumber, RefField } from '../../whatif/ui/common'
import './risk.css'

export function SensitivityDialog() {
  const controller = getController()
  const context = useMemo(() => controller?.context() ?? null, [controller])
  if (!controller || !context) return null
  return <Sensitivity controller={controller} context={context} />
}

interface RowSetting {
  mode: 'percent' | 'values'
  percent: string
  low: string
  high: string
}

function Sensitivity({ controller, context }: { controller: WhatIfController; context: DialogContext }) {
  const { risk } = controller
  const { unitId, sheetId } = context
  const [output, setOutput] = useState('')
  const [inputs, setInputs] = useState(() => (context.selection ? controller.refText(context.selection, context) : ''))
  const [percent, setPercent] = useState('10')
  const [settings, setSettings] = useState<Record<string, RowSetting>>({})
  const [spider, setSpider] = useState(false)
  const [error, setError] = useState<string | null>(null)
  const [busy, setBusy] = useState(false)

  const cells: CellRef[] | null = useMemo(() => parseCellList(inputs, context.sheets, sheetId, 64), [inputs, context.sheets, sheetId])
  const shown = (cells ?? []).slice(0, 64)
  const settingOf = (cell: CellRef): RowSetting => settings[cellKey(cell)] ?? { mode: 'percent', percent: '', low: '', high: '' }
  const update = (cell: CellRef, change: Partial<RowSetting>) => setSettings((previous) => ({ ...previous, [cellKey(cell)]: { ...settingOf(cell), ...change } }))
  const close = () => {
    controller.close('sensitivity')
    controller.focusGrid()
  }

  const run = async () => {
    const target = parseCellRef(output, context.sheets, sheetId)
    if (!target) return setError('Output cell: enter one cell, such as C56.')
    if (!cells || !cells.length) return setError('Input cells: enter cells such as C6,C7 or C6:C9.')
    const fallback = Number(percent) / 100
    if (!(fallback > 0)) return setError('Default change: enter a percentage greater than 0.')
    const specs = []
    for (const cell of shown) {
      const s = settingOf(cell)
      if (s.mode === 'values') {
        const low = Number(s.low)
        const high = Number(s.high)
        if (s.low.trim() === '' || s.high.trim() === '' || !Number.isFinite(low) || !Number.isFinite(high)) {
          return setError(`${risk.describeCell(unitId, cell, sheetId)}: enter a low and a high value.`)
        }
        specs.push({ cell, low, high })
      } else {
        const own = s.percent.trim() === '' ? fallback : Number(s.percent) / 100
        if (!(own > 0)) return setError(`${risk.describeCell(unitId, cell, sheetId)}: the percentage must be greater than 0.`)
        specs.push({ cell, percent: own })
      }
    }
    setBusy(true)
    setError(null)
    try {
      await controller.runSensitivity({ output: target, inputs: specs, spider }, unitId)
      close()
    } catch (problem) {
      setError(controller.describe(problem))
      setBusy(false)
    }
  }

  return (
    <DialogForm label="Sensitivity analysis" onSubmit={() => void run()} onCancel={close}>
      <RefField label="Output cell:" value={output} onChange={setOutput} controller={controller} context={context} autoFocus hint="The formula to explain, e.g. the share price" />
      <RefField label="Input cells:" value={inputs} onChange={setInputs} controller={controller} context={context} hint="Inputs moved one at a time; the others stay at their values" />
      <Field label="Default change (±%):">
        {(id) => <input id={id} className="wi-input rk-narrow" type="number" min="0" step="any" value={percent} onChange={(event) => setPercent(event.target.value)} />}
      </Field>
      {shown.length > 0 && (
        <div className="rk-table-wrap">
          <table className="rk-table">
            <thead>
              <tr><th>Input</th><th>Now</th><th>Range</th><th>Low</th><th>High</th></tr>
            </thead>
            <tbody>
              {shown.map((cell) => {
                const s = settingOf(cell)
                const base = risk.access.value(unitId, cell)
                const pct = s.percent.trim() === '' ? Number(percent) / 100 : Number(s.percent) / 100
                const label = risk.describeCell(unitId, cell, sheetId)
                return (
                  <tr key={cellKey(cell)}>
                    <td className="rk-label" title={label}>{label}</td>
                    <td>{typeof base === 'number' ? formatNumber(base) : '(not a number)'}</td>
                    <td>
                      <select className="wi-select rk-mode" aria-label={`${label}: range`} value={s.mode} onChange={(event) => update(cell, { mode: event.target.value as RowSetting['mode'] })}>
                        <option value="percent">± %</option>
                        <option value="values">Values</option>
                      </select>
                    </td>
                    {s.mode === 'percent' ? (
                      <>
                        <td colSpan={2}>
                          <input className="wi-input rk-narrow" type="number" min="0" step="any" aria-label={`${label}: percent`} placeholder={percent} value={s.percent} onChange={(event) => update(cell, { percent: event.target.value })} />
                          <span className="rk-muted">{typeof base === 'number' && pct > 0 ? ` ${formatNumber(base * (1 - pct))} … ${formatNumber(base * (1 + pct))}` : ''}</span>
                        </td>
                      </>
                    ) : (
                      <>
                        <td><input className="wi-input rk-narrow" type="number" step="any" aria-label={`${label}: low`} value={s.low} onChange={(event) => update(cell, { low: event.target.value })} /></td>
                        <td><input className="wi-input rk-narrow" type="number" step="any" aria-label={`${label}: high`} value={s.high} onChange={(event) => update(cell, { high: event.target.value })} /></td>
                      </>
                    )}
                  </tr>
                )
              })}
            </tbody>
          </table>
        </div>
      )}
      <label className="wi-check">
        <input type="checkbox" checked={spider} onChange={(event) => setSpider(event.target.checked)} />
        Also a spider plot (each input −20% … +20%)
      </label>
      <ErrorText>{error}</ErrorText>
      <Buttons>
        <Button primary submit disabled={busy}>{busy ? 'Calculating…' : 'OK'}</Button>
        <Button onClick={close}>Cancel</Button>
      </Buttons>
    </DialogForm>
  )
}
