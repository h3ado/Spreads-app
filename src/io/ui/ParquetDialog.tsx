import { useEffect, useState } from 'react'
import type { ParquetSource } from '../parquet'
import './io-ui.css'
import { useExitRef } from '../../app/motion'

export interface ParquetChoices {
  sheetId: string
  sheetName: string
  /** The used range of the active sheet, or null when it is empty. */
  used: { startRow: number; endRow: number; startColumn: number; endColumn: number } | null
  /** The selection when it spans more than one cell. */
  selection: { startRow: number; endRow: number; startColumn: number; endColumn: number; label: string } | null
  usedLabel: string | null
}

/**
 * Export → Parquet: what to write (the active sheet's used range, the selection or
 * a data table) and whether the first row of a range holds the column names.
 */
export function ParquetDialog({ choices, tables, busy, error, onSubmit, onCancel }: {
  choices: ParquetChoices
  tables: Array<{ id: string; name: string; rows: number }>
  busy: boolean
  error: string | null
  onSubmit: (source: ParquetSource, name: string) => void
  onCancel: () => void
}) {
  const initial = choices.selection ? 'selection' : choices.used ? 'used' : tables.length ? 'table' : 'used'
  const [kind, setKind] = useState<'used' | 'selection' | 'table'>(initial)
  const [tableId, setTableId] = useState(tables[0]?.id ?? '')
  const [header, setHeader] = useState(true)
  useEffect(() => {
    if (!tableId && tables[0]) setTableId(tables[0].id)
  }, [tables, tableId])
  const ready = kind === 'table' ? !!tableId : kind === 'selection' ? !!choices.selection : !!choices.used
  const submit = () => {
    if (!ready) return
    if (kind === 'table') {
      const table = tables.find((t) => t.id === tableId)
      onSubmit({ kind: 'table', tableId }, table?.name ?? 'table')
      return
    }
    const range = kind === 'selection' ? choices.selection! : choices.used!
    onSubmit({ kind: 'range', sheetId: choices.sheetId, range: { startRow: range.startRow, endRow: range.endRow, startColumn: range.startColumn, endColumn: range.endColumn }, header }, choices.sheetName)
  }
  // Pops in (app.css) and fades out when closed, without holding up the close (src/app/motion.ts).
  const exitRef = useExitRef()
  return (
    <div ref={exitRef} className="io-modal" role="presentation" onMouseDown={(event) => { if (event.target === event.currentTarget) onCancel() }}>
      <form
        className="io-modal__box io-parquet"
        role="dialog"
        aria-modal="true"
        aria-labelledby="io-parquet-title"
        onSubmit={(event) => {
          event.preventDefault()
          submit()
        }}
        onKeyDown={(event) => { if (event.key === 'Escape') onCancel() }}
      >
        <h2 id="io-parquet-title">Export as Parquet</h2>
        <fieldset className="io-parquet__choices">
          <legend>Data</legend>
          <label>
            <input type="radio" name="parquet-source" checked={kind === 'used'} disabled={!choices.used} onChange={() => setKind('used')} />
            Used range of “{choices.sheetName}”{choices.usedLabel ? ` (${choices.usedLabel})` : ' (empty)'}
          </label>
          <label>
            <input type="radio" name="parquet-source" checked={kind === 'selection'} disabled={!choices.selection} onChange={() => setKind('selection')} />
            Selected cells{choices.selection ? ` (${choices.selection.label})` : ''}
          </label>
          <label>
            <input type="radio" name="parquet-source" checked={kind === 'table'} disabled={!tables.length} onChange={() => setKind('table')} />
            Data table
            <select aria-label="Data table" value={tableId} disabled={kind !== 'table' || !tables.length} onChange={(event) => setTableId(event.target.value)}>
              {tables.map((table) => <option key={table.id} value={table.id}>{table.name} ({table.rows.toLocaleString()} rows)</option>)}
              {!tables.length && <option value="">No data tables</option>}
            </select>
          </label>
        </fieldset>
        <label className="io-parquet__header">
          <input type="checkbox" checked={header} disabled={kind === 'table'} onChange={(event) => setHeader(event.target.checked)} />
          First row holds the column names
        </label>
        <p className="io-parquet__note">Column types are inferred: numbers, dates (cells formatted as dates), TRUE/FALSE and text.</p>
        {error && <p className="io-modal__error" role="alert">{error}</p>}
        {busy && <p className="io-modal__busy" role="status">Writing Parquet…</p>}
        <div className="io-modal__actions">
          <button type="button" onClick={onCancel}>Cancel</button>
          <button type="submit" disabled={!ready || busy}>Export</button>
        </div>
      </form>
    </div>
  )
}
