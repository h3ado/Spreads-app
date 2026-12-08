/**
 * Data Table: the selected range becomes a table once a row and/or column
 * input cell is given. If the selection is inside an existing table, the
 * dialog offers to remove it instead.
 */
import { useMemo, useState } from 'react'
import type { DialogContext, WhatIfController } from '../controller'
import { getController } from '../current'
import { tableFormulaText } from '../datatable'
import { type CellRef, formatRef, parseCellRef, rangeText } from '../refs'
import { Button, Buttons, DialogForm, ErrorText, RefField } from './common'

export function DataTableDialog() {
  const controller = getController()
  const context = useMemo(() => controller?.context() ?? null, [controller])
  if (!controller || !context) return null
  return <DataTableForm controller={controller} context={context} />
}

function DataTableForm({ controller, context }: { controller: WhatIfController; context: DialogContext }) {
  const { service } = controller
  const selection = context.selection
  const existing = useMemo(() => {
    if (!selection) return null
    return service.tableAt({ sheetId: context.sheetId, row: selection.startRow, column: selection.startColumn }, context.unitId)
  }, [service, selection, context])
  const [rowInput, setRowInput] = useState('')
  const [columnInput, setColumnInput] = useState('')
  const [error, setError] = useState<string | null>(null)

  const close = () => {
    controller.close('data-table')
    controller.focusGrid()
  }

  if (existing) {
    const label = (cell: CellRef) => formatRef({ sheetId: cell.sheetId, startRow: cell.row, endRow: cell.row, startColumn: cell.column, endColumn: cell.column }, context.sheets, context.sheetId, false)
    const remove = () => {
      service.removeDataTables(context.sheetId, [existing.id], context.unitId)
      close()
    }
    return (
      <DialogForm label="Data Table" onSubmit={close} onCancel={close}>
        <div>{`The selection is part of the data table at ${rangeText(existing.range)}:`}</div>
        <div><code>{tableFormulaText(existing, label)}</code></div>
        <div className="wi-note">Its results are calculated and cannot be edited. Removing the table empties them.</div>
        <Buttons>
          <Button onClick={remove}>Remove table</Button>
          <Button primary submit>Close</Button>
        </Buttons>
      </DialogForm>
    )
  }

  const create = () => {
    if (!selection) return setError('Select the table range first.')
    const parse = (text: string, label: string): CellRef | null | undefined => {
      if (!text.trim()) return undefined
      const cell = parseCellRef(text, context.sheets, context.sheetId)
      if (!cell) setError(`${label}: enter a single cell, such as B3.`)
      return cell
    }
    const row = parse(rowInput, 'Row input cell')
    if (row === null) return
    const column = parse(columnInput, 'Column input cell')
    if (column === null) return
    try {
      const { startRow, endRow, startColumn, endColumn } = selection
      service.createDataTable(context.sheetId, {
        range: { startRow, endRow, startColumn, endColumn },
        ...(row ? { rowInput: row } : {}),
        ...(column ? { columnInput: column } : {}),
      }, context.unitId)
      close()
    } catch (problem) {
      setError(controller.describe(problem))
    }
  }

  return (
    <DialogForm label="Data Table" onSubmit={create} onCancel={close}>
      <div className="wi-note">{selection ? `Table range: ${rangeText(selection)}` : 'No range is selected.'}</div>
      <RefField label="Row input cell:" value={rowInput} onChange={setRowInput} controller={controller} context={context} autoFocus hint="Receives the values in the top row" />
      <RefField label="Column input cell:" value={columnInput} onChange={setColumnInput} controller={controller} context={context} hint="Receives the values in the left column" />
      <ErrorText>{error}</ErrorText>
      <Buttons>
        <Button primary submit>OK</Button>
        <Button onClick={close}>Cancel</Button>
      </Buttons>
    </DialogForm>
  )
}
