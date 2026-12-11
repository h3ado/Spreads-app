/**
 * The Queries & Connections side panel: every query with its status (Edit,
 * Refresh, Duplicate, Reference, Rename, Delete), the data connections, and
 * where to start a new query (the selection, a connection, a data table).
 */
import { useEffect, useState, useSyncExternalStore } from 'react'
import type { QueryController } from '../controller'
import type { Query } from '../model'
import './query.css'

function relativeTime(iso: string | null | undefined): string {
  if (!iso) return 'never'
  const ms = Date.now() - Date.parse(iso)
  if (!Number.isFinite(ms)) return 'unknown'
  if (ms < 60_000) return 'just now'
  if (ms < 3_600_000) return `${Math.round(ms / 60_000)} min ago`
  if (ms < 86_400_000) return `${Math.round(ms / 3_600_000)} h ago`
  return new Date(iso).toLocaleString()
}

export function QueriesPanel({ controller, onConnections }: { controller: QueryController; onConnections(): void }) {
  useSyncExternalStore(controller.subscribe, controller.getVersion)
  const queries = controller.list()
  const connections = controller.connections()
  const [tables, setTables] = useState<Array<{ id: string; name: string }> | null>(null)
  const [message, setMessage] = useState<string | null>(null)
  const [renaming, setRenaming] = useState<string | null>(null)

  useEffect(() => {
    let live = true
    controller.dataTables().then((t) => live && setTables(t), () => live && setTables([]))
    return () => {
      live = false
    }
  }, [controller, controller.getVersion()])

  const run = (result: string | null | undefined | void) => setMessage(typeof result === 'string' ? result : null)
  const anyRunning = queries.some((q) => controller.isRunning(q.id))

  return (
    <div className="qp-panel" onKeyDown={(e) => e.stopPropagation()}>
      <div className="qp-bar">
        <select aria-label="New query" value="" onChange={(e) => {
          const [kind, id] = e.target.value.split(':')
          if (kind === 'sel') controller.fromSelection()
          else if (kind === 'conn') controller.createFrom({ kind: 'connection', connectionId: id })
          else if (kind === 'table') controller.createFrom({ kind: 'data-table', tableId: id })
          else if (kind === 'query') controller.createFrom({ kind: 'query', queryId: id })
        }}>
          <option value="">New Query…</option>
          <option value="sel:">From Table/Range (selection)</option>
          {connections.length > 0 && <optgroup label="From a data connection">{connections.map((c) => <option key={c.id} value={`conn:${c.id}`}>{c.name}</option>)}</optgroup>}
          {tables && tables.length > 0 && <optgroup label="From a data table">{tables.map((t) => <option key={t.id} value={`table:${t.id}`}>{t.name}</option>)}</optgroup>}
          {queries.length > 0 && <optgroup label="From another query">{queries.map((q) => <option key={q.id} value={`query:${q.id}`}>{q.name}</option>)}</optgroup>}
        </select>
        <button type="button" disabled={!queries.length || anyRunning} onClick={() => void controller.refreshAll({ interactive: true })}>Refresh All</button>
      </div>
      {message && <div className="qp-message" role="alert">{message}</div>}

      <h4 className="qp-heading">Queries ({queries.length})</h4>
      {!queries.length && <p className="qp-empty">No queries yet. Select a range or table and use Data › From Table/Range, or pick a source above. A query cleans and reshapes data in steps you can change later, and refreshes with its source.</p>}
      <ul className="qp-list">
        {queries.map((query: Query) => {
          const running = controller.isRunning(query.id)
          return (
            <li key={query.id} className="qp-item">
              <div className="qp-item__head">
                {renaming === query.id ? (
                  <input
                    autoFocus
                    defaultValue={query.name}
                    aria-label="Query name"
                    onBlur={(e) => {
                      run(controller.rename(query.id, e.target.value))
                      setRenaming(null)
                    }}
                    onKeyDown={(e) => {
                      if (e.key === 'Enter') (e.target as HTMLInputElement).blur()
                      if (e.key === 'Escape') setRenaming(null)
                    }}
                  />
                ) : <span className="qp-item__name" title={query.name} onDoubleClick={() => setRenaming(query.id)}>{query.name}</span>}
                <span className="qp-item__steps">{query.steps.length} step{query.steps.length === 1 ? '' : 's'}</span>
              </div>
              <div className="qp-item__meta">{controller.sourceLabel(query.source)} → {controller.destinationLabel(query.destination)}</div>
              <div className="qp-item__meta">
                {running ? 'Refreshing…' : `Refreshed ${relativeTime(query.lastRefreshed)}${typeof query.rowCount === 'number' ? ` · ${query.rowCount.toLocaleString()} rows` : ''}`}
              </div>
              {query.lastError && <div className="qp-item__error">{query.lastError}</div>}
              <div className="qp-item__actions">
                <button type="button" onClick={() => controller.edit(query.id)}>Edit</button>
                <button type="button" disabled={running} onClick={() => void controller.refresh(query.id, { interactive: true })}>Refresh</button>
                <button type="button" onClick={() => run(controller.duplicate(query.id) ? null : 'Could not duplicate it.')} title="A copy with the same source and steps">Duplicate</button>
                <button type="button" onClick={() => run(controller.reference(query.id) ? null : 'Could not reference it.')} title="A new query that starts from this one's result">Reference</button>
                <button type="button" onClick={() => setRenaming(query.id)}>Rename</button>
                <button type="button" onClick={() => {
                  if (window.confirm(`Delete the query "${query.name}"? The data it loaded stays. (Undo brings the query back.)`)) run(controller.remove(query.id))
                }}>Delete</button>
              </div>
            </li>
          )
        })}
      </ul>

      <h4 className="qp-heading">Connections ({connections.length})</h4>
      {!connections.length && <p className="qp-empty">No data connections. Use Data › Get Data to add one.</p>}
      <ul className="qp-list">
        {connections.map((c) => (
          <li key={c.id} className="qp-item">
            <div className="qp-item__head"><span className="qp-item__name">{c.name}</span></div>
            <div className="qp-item__actions">
              <button type="button" onClick={() => controller.createFrom({ kind: 'connection', connectionId: c.id })}>New Query</button>
            </div>
          </li>
        ))}
      </ul>
      {connections.length > 0 && <button type="button" onClick={onConnections}>Open the Connections panel</button>}
    </div>
  )
}
