/**
 * The Data side panel: the workbook's data tables (what they hold, where their rows
 * are saved, what can be done with them), running imports and the list of pivots.
 */
import { useEffect, useState } from 'react'
import type { DataController, TableInfo } from '../controller'
import { formatBytes, formatCount } from '../model'

function storageText(info: TableInfo): { text: string; tone: 'ok' | 'warn' | 'bad' | 'idle' } {
  if (info.status.state === 'missing') return { text: 'Data not available on this computer', tone: 'bad' }
  if (info.status.state === 'error') return { text: `Could not load: ${info.status.message ?? 'unknown error'}`, tone: 'bad' }
  if (info.status.state === 'loading') return { text: 'Loading…', tone: 'idle' }
  if (info.storage === null) return { text: 'Preparing for save…', tone: 'idle' }
  if (info.storage === 'embedded') return { text: `Saved inside the workbook file (${formatBytes(info.bytes ?? 0)})`, tone: 'ok' }
  return { text: `Kept in this browser, not in the file (${formatBytes(info.bytes ?? 0)}); keep the original file to open it elsewhere`, tone: 'warn' }
}

function TableCard({ controller, info }: { controller: DataController; info: TableInfo }) {
  const { table, status } = info
  const [open, setOpen] = useState(false)
  const [name, setName] = useState(table.name)
  const [problem, setProblem] = useState<string | null>(null)
  const [busy, setBusy] = useState(false)
  useEffect(() => setName(table.name), [table.name])
  const ready = status.state === 'ready'
  const storage = storageText(info)

  const rename = () => {
    const result = controller.renameTable(table.id, name)
    setProblem(result)
    if (result) setName(table.name)
  }
  const act = async (work: () => Promise<unknown>) => {
    setBusy(true)
    try {
      await work()
    } finally {
      setBusy(false)
    }
  }
  const relink = () => act(async () => {
    const picked = await controller.pickFile()
    if (!picked) return
    let result = await controller.relinkTable(table.id, picked.file, { handle: picked.handle })
    if (result === 'different' && window.confirm(`"${picked.file.name}" is not the file this table was imported from (${table.source.fileName}); its contents differ.\n\nUse it anyway?`)) {
      result = await controller.relinkTable(table.id, picked.file, { handle: picked.handle, force: true })
    }
  })

  return (
    <li className="sd-card" data-table={table.name}>
      <div className="sd-card__head">
        <input
          className="sd-card__name"
          aria-label="Table name"
          value={name}
          onChange={(event) => setName(event.target.value)}
          onBlur={rename}
          onKeyDown={(event) => {
            if (event.key === 'Enter') (event.target as HTMLInputElement).blur()
          }}
        />
        <button type="button" className="sd-link" aria-expanded={open} onClick={() => setOpen((value) => !value)}>{open ? 'Hide columns' : 'Columns'}</button>
      </div>
      {problem && <p className="sd-note sd-note--error" role="alert">{problem}</p>}
      <p className="sd-card__meta">
        {formatCount(table.rowCount)} rows · {table.columns.length} columns · from {table.source.range ? `cells ${table.source.fileName}` : `${table.source.fileName || 'a file'} (${formatBytes(table.source.size)})`}
      </p>
      <p className={`sd-badge sd-badge--${storage.tone}`} data-testid="storage">{storage.text}</p>
      {open && (
        <ul className="sd-columns">
          {table.columns.map((column) => (
            <li key={column.name}><span>{column.name}</span><code>{column.type}</code></li>
          ))}
          {controller.model.calculatedColumns(table.id).map((column) => (
            <li key={column.id} title={`= ${column.expression}`}><span>{column.name} <em className="sd-calc">calculated</em></span><code>{column.type}</code></li>
          ))}
        </ul>
      )}
      <div className="sd-card__actions">
        {status.state === 'missing' || status.state === 'error'
          ? <button type="button" className="sd-button sd-button--primary" disabled={busy} onClick={() => void relink()}>Re-link file…</button>
          : (
            <>
              <button type="button" className="sd-button" disabled={!ready} onClick={() => void controller.openTableViewer(table.id)}>Open viewer</button>
              <button type="button" className="sd-button" disabled={!ready} onClick={() => void controller.pivots.create({ kind: 'table', tableId: table.id })}>Create pivot</button>
              <button type="button" className="sd-button" disabled={!ready || busy} onClick={() => void act(() => controller.copyTableToSheet(table.id))}>Copy to sheet</button>
              <button type="button" className="sd-button" disabled={!ready} title="Show the table as a sheet tab backed by the database: any number of rows, sort, filter, formulas over its columns" onClick={() => void controller.commands.executeCommand('bigsheet.convert-table', { tableId: table.id })}>Data sheet</button>
              <button type="button" className="sd-button" disabled={!ready || busy} onClick={() => void act(() => controller.refreshTable(table.id))}>{table.source.range ? 'Refresh from cells' : 'Refresh from file'}</button>
            </>
          )}
        <button
          type="button"
          className="sd-button sd-button--danger"
          onClick={() => {
            if (window.confirm(`Delete the table "${table.name}"? Pivots and formulas that read it will stop working. (Undo brings it back.)`)) controller.deleteTable(table.id)
          }}
        >
          Delete
        </button>
      </div>
    </li>
  )
}

export function TablesPanel({ controller }: { controller: DataController }) {
  const tables = controller.tables()
  const jobs = controller.importJobs()
  const pivots = controller.pivots.list()
  const [unused, setUnused] = useState<{ ids: string[]; bytes: number } | null>(null)
  // Stored data is looked up when the panel opens and after tables change, not on every repaint.
  useEffect(() => {
    let live = true
    controller.unusedStorage().then((result) => live && setUnused(result), () => {})
    return () => {
      live = false
    }
  }, [controller, tables.length])

  return (
    <div className="sd-panel">
      <div className="sd-panel__actions">
        <button type="button" className="sd-button sd-button--primary" onClick={() => void controller.pickAndImport()}>Import file…</button>
        <button type="button" className="sd-button" onClick={() => void controller.createPivotFromContext()}>Pivot table</button>
        <button type="button" className="sd-button" disabled={pivots.length === 0} onClick={() => void controller.pivots.refreshAll()}>Refresh all</button>
        <button type="button" className="sd-button" title="Make a data table from the selected cells (first row = column names); it follows edits to those cells" onClick={() => void controller.importSelection()}>Add range as table</button>
        <button type="button" className="sd-button" disabled={tables.length === 0} title="Relationships between tables, measures and calculated columns" onClick={() => void controller.model.openDialog()}>Relationships…</button>
      </div>
      <p className="sd-note">CSV, TSV, Parquet, JSON and NDJSON files of any size. The rows stay in a database beside the sheet; pivot them, browse them, or query them with =SQL().</p>

      {jobs.map((job) => (
        <div key={job.id} className="sd-job" role="status">
          <div className="sd-job__text">
            <span>Importing {job.fileName}… {job.stage === 'finishing' ? 'finishing' : job.fraction !== null ? `${Math.round(job.fraction * 100)}%` : ''}</span>
            <button type="button" className="sd-link" onClick={() => job.cancel()}>Cancel</button>
          </div>
          <progress value={job.fraction ?? undefined} max={1} />
        </div>
      ))}

      <h3>Tables</h3>
      {tables.length === 0 ? <p className="sd-note">No data tables yet.</p> : (
        <ul className="sd-list">
          {tables.map((info) => <TableCard key={info.table.id} controller={controller} info={info} />)}
        </ul>
      )}

      <h3>Pivot tables</h3>
      {pivots.length === 0 ? <p className="sd-note">No pivot tables yet. Select cells with a header row, or use "Create pivot" on a table.</p> : (
        <ul className="sd-list">
          {pivots.map((pivot) => (
            <li key={pivot.id} className="sd-row">
              <button type="button" className="sd-link" onClick={() => controller.selectPivot(pivot.id)}>{pivot.name}</button>
              <span className="sd-note">{controller.pivots.sourceLabel(pivot)}{controller.pivots.isStale(pivot.id) ? ' · needs refresh' : ''}</span>
            </li>
          ))}
        </ul>
      )}

      {controller.extensionSource() === 'remote' && (
        <p className="sd-note">Parquet/JSON support was downloaded from extensions.duckdb.org for this session, because this copy of the app does not ship it.</p>
      )}
      {unused && unused.ids.length > 0 && (
        <p className="sd-note">
          This browser also stores {formatBytes(unused.bytes)} of table data for other workbooks.{' '}
          <button
            type="button"
            className="sd-link"
            onClick={() => {
              if (window.confirm('Delete stored data of tables that are not in this workbook? Other workbooks that refer to it will ask for their files again.')) void controller.clearUnusedStorage().then(() => setUnused({ ids: [], bytes: 0 }))
            }}
          >
            Delete it
          </button>
        </p>
      )}
    </div>
  )
}
