/**
 * The Connections side panel: the list (status, Refresh, Edit, Delete, Refresh
 * All) and the editor for one connection with a preview of its first rows,
 * where each column's detected type can be changed before loading.
 */
import { useEffect, useMemo, useRef, useState, useSyncExternalStore } from 'react'
import { columnName, parseCell } from '../../io/a1'
import type { FetchedTable } from '../client'
import { previewText, withColumnTypes } from '../convert'
import type { ConnectionsController } from '../controller'
import { type Column, type ColumnType, type Connection, type ConnectionKind, KIND_LABELS, MAX_INTERVAL_MINUTES, MIN_INTERVAL_MINUTES, type Scalar, suggestName } from '../model'
import { areaLabel } from '../sheet'
import './connections.css'

const TYPE_LABELS: Record<ColumnType, string> = { text: 'Text', number: 'Number', boolean: 'TRUE/FALSE', date: 'Date', datetime: 'Date & time' }
const ENCODINGS = ['utf-8', 'utf-16le', 'utf-16be', 'windows-1252', 'iso-8859-1', 'iso-8859-15', 'shift_jis', 'gb18030', 'big5', 'euc-kr']
const DELIMITERS: Array<{ value: string; label: string }> = [
  { value: '', label: 'Detect' }, { value: ',', label: 'Comma' }, { value: ';', label: 'Semicolon' }, { value: '\t', label: 'Tab' }, { value: '|', label: 'Pipe' },
]

function relativeTime(iso: string | null | undefined): string {
  if (!iso) return 'never'
  const ms = Date.now() - Date.parse(iso)
  if (!Number.isFinite(ms)) return 'unknown'
  if (ms < 60_000) return 'just now'
  if (ms < 3_600_000) return `${Math.round(ms / 60_000)} min ago`
  if (ms < 86_400_000) return `${Math.round(ms / 3_600_000)} h ago`
  return new Date(iso).toLocaleString()
}

export function ConnectionsPanel({ controller }: { controller: ConnectionsController }) {
  useSyncExternalStore(controller.subscribe, controller.getVersion)
  const request = controller.request
  return (
    <div className="conn-panel" onKeyDown={(event) => event.stopPropagation()}>
      {request.mode === 'list'
        ? <ConnectionList controller={controller} />
        : <ConnectionEditor
            key={request.mode === 'edit' ? request.id : `new-${request.kind}`}
            controller={controller}
            initial={request.mode === 'edit' ? controller.get(request.id) ?? controller.draft('url-csv') : controller.draft(request.kind)}
            isNew={request.mode === 'create'}
          />}
    </div>
  )
}

function destinationText(controller: ConnectionsController, connection: Connection): string {
  const d = connection.destination
  if (d.kind === 'duckdb') return `Data table ${d.table}`
  const sheet = controller.sheetName(d.sheetId)
  const where = connection.area && connection.area.sheetId === d.sheetId ? areaLabel(connection.area) : `${columnName(d.column)}${d.row + 1}`
  return `${sheet ?? '(deleted sheet)'}!${where}${d.table ? ' (table)' : ''}`
}

function ConnectionList({ controller }: { controller: ConnectionsController }) {
  const connections = controller.list()
  const anyRunning = connections.some((c) => controller.isRunning(c.id))
  return (
    <>
      <div className="conn-bar">
        <select aria-label="Get data" value="" onChange={(event) => event.target.value && controller.openPanel({ mode: 'create', kind: event.target.value as ConnectionKind })}>
          <option value="">Get Data…</option>
          <option value="url-csv">From URL (CSV/JSON)</option>
          <option value="rest">From REST API</option>
          <option value="google-sheets">From Google Sheets</option>
          <option value="postgres">From Database (Postgres)</option>
        </select>
        <button type="button" disabled={!connections.length || anyRunning} onClick={() => void controller.refreshAll({ interactive: true })}>Refresh All</button>
      </div>
      {controller.awaitingConsent() && (
        <div className="conn-consent" role="alert">
          <p>This workbook refreshes some connections by itself (when opened or on a timer). That stays off for a workbook opened from a file until you allow it.</p>
          <button type="button" onClick={() => controller.allowAutomatic()}>Allow automatic refresh</button>
        </div>
      )}
      {!connections.length && <p className="conn-empty">No data connections yet. Choose Get Data to load a CSV or JSON address, a REST API, a Google Sheet or a Postgres query into the sheet.</p>}
      <ul className="conn-list">
        {connections.map((connection) => {
          const running = controller.isRunning(connection.id)
          const next = connection.refresh.mode === 'interval' ? controller.nextRefreshAt(connection.id) : null
          return (
            <li key={connection.id} className="conn-item">
              <div className="conn-item__head">
                <span className="conn-item__name">{connection.name}</span>
                <span className="conn-item__kind">{KIND_LABELS[connection.kind]}</span>
              </div>
              <div className="conn-item__meta">{destinationText(controller, connection)}</div>
              <div className="conn-item__meta">
                {running ? 'Refreshing…' : `Refreshed ${relativeTime(connection.lastRefreshed)}`}
                {typeof connection.rowCount === 'number' && !running ? ` · ${connection.rowCount.toLocaleString()} rows${connection.truncated ? ' (row limit reached)' : ''}` : ''}
                {connection.refresh.mode === 'open' ? ' · on open' : ''}
                {connection.refresh.mode === 'interval' ? ` · every ${connection.refresh.minutes} min${next ? `, next ${new Date(next).toLocaleTimeString()}` : controller.awaitingConsent() ? ' (paused)' : ''}` : ''}
              </div>
              {connection.lastError && <div className="conn-item__error">{connection.lastError}</div>}
              <div className="conn-item__actions">
                {running
                  ? <button type="button" onClick={() => controller.cancel(connection.id)}>Cancel</button>
                  : <button type="button" onClick={() => void controller.refresh(connection.id, { interactive: true })}>Refresh</button>}
                <button type="button" onClick={() => controller.openPanel({ mode: 'edit', id: connection.id })}>Edit</button>
                <button type="button" onClick={() => {
                  if (window.confirm(`Delete the connection "${connection.name}"? The data it loaded stays where it is.`)) controller.remove(connection.id)
                }}>Delete</button>
              </div>
            </li>
          )
        })}
      </ul>
    </>
  )
}

function paramsText(params: Scalar[] | undefined): string {
  return (params ?? []).map((value) => (value === null ? 'NULL' : String(value))).join('\n')
}

function parseParams(text: string): Scalar[] {
  return text.split('\n').filter((line, i, all) => line !== '' || i < all.length - 1).map((line) => {
    const t = line.trim()
    if (t === 'NULL') return null
    if (t === 'TRUE' || t === 'FALSE') return t === 'TRUE'
    if (/^[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?$/.test(t) && !/^[+-]?0\d/.test(t)) return Number(t)
    return line
  })
}

function ConnectionEditor({ controller, initial, isNew }: { controller: ConnectionsController; initial: Connection; isNew: boolean }) {
  const [draft, setDraft] = useState<Connection>(initial)
  const [cell, setCell] = useState(() => (initial.destination.kind === 'sheet' ? `${columnName(initial.destination.column)}${initial.destination.row + 1}` : 'A1'))
  const [paramText, setParamText] = useState(() => paramsText(initial.settings.params))
  const [error, setError] = useState<string | null>(null)
  const [preview, setPreview] = useState<FetchedTable | null>(null)
  const [previewing, setPreviewing] = useState(false)
  const abort = useRef<AbortController | null>(null)
  const sources = controller.cachedSources()
  useEffect(() => {
    void controller.sources()
    return () => abort.current?.abort()
  }, [controller])

  const s = draft.settings
  const set = (patch: Partial<Connection>) => setDraft((d) => ({ ...d, ...patch }))
  const setSettings = (patch: Partial<Connection['settings']>) => setDraft((d) => ({ ...d, settings: { ...d.settings, ...patch } }))
  const setCsv = (patch: NonNullable<Connection['settings']['csv']>) => setSettings({ csv: { ...s.csv, ...patch } })
  const sheets = controller.sheets()
  const sourceList = (sources?.sources ?? []).filter((source) => (draft.kind === 'postgres' ? source.kind === 'postgres' : source.kind === 'rest'))
  const showsCsv = draft.kind === 'url-csv' || draft.kind === 'google-sheets' || (draft.kind === 'rest' && s.format === 'csv')
  const showsJson = draft.kind === 'url-json' || (draft.kind === 'rest' && (s.format ?? 'json') === 'json')

  /** The draft as it will be saved (cell address and parameters read from their fields). */
  const complete = (): Connection | null => {
    let destination = draft.destination
    if (destination.kind === 'sheet') {
      const at = parseCell(cell.trim())
      if (!at) {
        setError('Enter the top-left cell of the result, like A1.')
        return null
      }
      destination = { ...destination, row: at.row, column: at.column }
    }
    const settings = { ...draft.settings }
    if (draft.kind === 'postgres') settings.params = parseParams(paramText)
    if (!settings.params?.length) delete settings.params
    return { ...draft, destination, settings }
  }

  const runPreview = async () => {
    setError(null)
    abort.current?.abort()
    const controllerAbort = new AbortController()
    abort.current = controllerAbort
    const next = complete()
    if (!next) return
    setPreviewing(true)
    try {
      setPreview(await controller.preview(next, controllerAbort.signal))
    } catch (e) {
      if ((e as DOMException)?.name !== 'AbortError') setError(e instanceof Error ? e.message : String(e))
      setPreview(null)
    } finally {
      if (abort.current === controllerAbort) setPreviewing(false)
    }
  }

  const save = async (load: boolean) => {
    setError(null)
    const next = complete()
    if (!next) return
    const problem = controller.save(next)
    if (problem) {
      setError(problem)
      return
    }
    controller.openPanel({ mode: 'list' })
    if (load) await controller.refresh(next.id, { interactive: true })
  }

  const shown = useMemo(() => (preview ? withColumnTypes(preview, draft.columnTypes) : null), [preview, draft.columnTypes])
  const setType = (column: Column, type: ColumnType) => {
    const detected = preview?.columns.find((c) => c.name === column.name)?.type
    const types = { ...draft.columnTypes }
    if (type === detected) delete types[column.name]
    else types[column.name] = type
    set({ columnTypes: Object.keys(types).length ? types : undefined })
  }

  return (
    <form className="conn-editor" onSubmit={(event) => {
      event.preventDefault()
      void save(true)
    }}>
      <h3>{isNew ? 'New connection' : `Edit ${initial.name}`}</h3>
      <label className="conn-field">
        <span>Source</span>
        <select value={draft.kind === 'url-json' ? 'url-csv' : draft.kind} onChange={(event) => {
          const kind = event.target.value as ConnectionKind
          setPreview(null)
          set({ kind, settings: kind === 'rest' ? { method: 'GET', format: 'json' } : kind === 'postgres' ? {} : { csv: { header: true }, url: s.url } })
        }}>
          <option value="url-csv">URL (CSV or JSON)</option>
          <option value="rest">REST API</option>
          <option value="google-sheets">Google Sheets</option>
          <option value="postgres">Database (Postgres)</option>
        </select>
      </label>
      {(draft.kind === 'url-csv' || draft.kind === 'url-json') && (
        <>
          <label className="conn-field"><span>URL</span><input type="url" required placeholder="https://example.com/data.csv" value={s.url ?? ''} onChange={(e) => setSettings({ url: e.target.value })} /></label>
          <div className="conn-field conn-field--inline">
            <span>Format</span>
            <label><input type="radio" checked={draft.kind === 'url-csv'} onChange={() => set({ kind: 'url-csv' })} /> CSV</label>
            <label><input type="radio" checked={draft.kind === 'url-json'} onChange={() => set({ kind: 'url-json' })} /> JSON</label>
          </div>
        </>
      )}
      {draft.kind === 'google-sheets' && (
        <label className="conn-field"><span>Sheet URL</span><input type="url" required placeholder="https://docs.google.com/spreadsheets/d/…/edit#gid=0" value={s.url ?? ''} onChange={(e) => setSettings({ url: e.target.value })} />
          <small>The sheet must be shared as “Anyone with the link” or published to the web.</small></label>
      )}
      {draft.kind === 'rest' && (
        <>
          <label className="conn-field"><span>Credentials</span>
            <select value={s.source ?? ''} onChange={(e) => setSettings({ source: e.target.value || undefined })}>
              <option value="">None (public URL)</option>
              {sourceList.map((source) => <option key={source.name} value={source.name}>Source: {source.name}</option>)}
              {s.source && !sourceList.some((source) => source.name === s.source) && <option value={s.source}>Source: {s.source} (not configured on this server)</option>}
            </select>
            <small>{sourceList.length ? 'A source keeps its URL and API key on the server (.env.local).' : 'No REST sources are configured on the server. See docs/data-connections.md.'}</small>
          </label>
          {s.source
            ? <label className="conn-field"><span>Path</span><input placeholder="/orders?status=open" value={s.path ?? ''} onChange={(e) => setSettings({ path: e.target.value })} /></label>
            : <label className="conn-field"><span>URL</span><input type="url" placeholder="https://api.example.com/items" value={s.url ?? ''} onChange={(e) => setSettings({ url: e.target.value })} /></label>}
          <div className="conn-field conn-field--inline">
            <span>Method</span>
            <select aria-label="Method" value={s.method ?? 'GET'} onChange={(e) => setSettings({ method: e.target.value as 'GET' | 'POST' })}><option>GET</option><option>POST</option></select>
            <span>Answer</span>
            <select aria-label="Answer" value={s.format ?? 'json'} onChange={(e) => setSettings({ format: e.target.value as 'csv' | 'json' })}><option value="json">JSON</option><option value="csv">CSV</option></select>
          </div>
          {s.method === 'POST' && <label className="conn-field"><span>Body (JSON)</span><textarea rows={3} value={s.body ?? ''} onChange={(e) => setSettings({ body: e.target.value })} /></label>}
        </>
      )}
      {draft.kind === 'postgres' && (
        <>
          <label className="conn-field"><span>Database</span>
            <select required value={s.source ?? ''} onChange={(e) => setSettings({ source: e.target.value || undefined })}>
              <option value="">Choose a source…</option>
              {sourceList.map((source) => <option key={source.name} value={source.name}>{source.name}</option>)}
              {s.source && !sourceList.some((source) => source.name === s.source) && <option value={s.source}>{s.source} (not configured on this server)</option>}
            </select>
            {!sourceList.length && <small>No databases are configured. Add CONN_&lt;NAME&gt;_URL=postgres://… to .env.local on the server (docs/data-connections.md).</small>}
          </label>
          <label className="conn-field"><span>Query (read-only)</span><textarea className="conn-sql" rows={6} spellCheck={false} placeholder="select region, sum(amount) from sales where year = $1 group by region" value={s.sql ?? ''} onChange={(e) => setSettings({ sql: e.target.value })} /></label>
          <label className="conn-field"><span>Parameters ($1, $2… one per line)</span><textarea rows={2} spellCheck={false} value={paramText} onChange={(e) => setParamText(e.target.value)} /></label>
        </>
      )}
      {showsJson && <label className="conn-field"><span>Records at (JSON path)</span><input placeholder="$.data.items (empty: find the list)" value={s.jsonPath ?? ''} onChange={(e) => setSettings({ jsonPath: e.target.value || undefined })} /></label>}
      {showsCsv && (
        <div className="conn-field conn-field--inline">
          <span>Delimiter</span>
          <select aria-label="Delimiter" value={s.csv?.delimiter ?? ''} onChange={(e) => setCsv({ delimiter: e.target.value || undefined })}>{DELIMITERS.map((d) => <option key={d.label} value={d.value}>{d.label}</option>)}</select>
          <span>Encoding</span>
          <select aria-label="Encoding" value={s.csv?.encoding ?? 'utf-8'} onChange={(e) => setCsv({ encoding: e.target.value })}>{ENCODINGS.map((name) => <option key={name}>{name}</option>)}</select>
          <label><input type="checkbox" checked={s.csv?.header !== false} onChange={(e) => setCsv({ header: e.target.checked })} /> Header row</label>
        </div>
      )}

      <fieldset className="conn-group">
        <legend>Load to</legend>
        <label className="conn-choice"><input type="radio" checked={draft.destination.kind === 'sheet'} onChange={() => set({ destination: { kind: 'sheet', sheetId: sheets[0]?.id ?? '', row: 0, column: 0, table: false } })} /> Cells</label>
        {draft.destination.kind === 'sheet' && (
          <div className="conn-field conn-field--inline conn-indent">
            <select aria-label="Sheet" value={draft.destination.sheetId} onChange={(e) => set({ destination: { ...draft.destination, sheetId: e.target.value } as Connection['destination'] })}>
              {sheets.map((sheet) => <option key={sheet.id} value={sheet.id}>{sheet.name}</option>)}
            </select>
            <input aria-label="Top-left cell" className="conn-cell" value={cell} onChange={(e) => setCell(e.target.value)} />
            <label><input type="checkbox" checked={draft.destination.table} onChange={(e) => set({ destination: { ...draft.destination, table: e.target.checked } as Connection['destination'] })} /> As a table</label>
          </div>
        )}
        <label className="conn-choice"><input type="radio" checked={draft.destination.kind === 'duckdb'} onChange={() => set({ destination: { kind: 'duckdb', table: (draft.name || suggestName(draft.kind, s)).replace(/[^A-Za-z0-9_]+/g, '_').replace(/^[^A-Za-z]+/, '') || 'connection' } })} /> Data table (DuckDB, for SQL() and pivots)</label>
        {draft.destination.kind === 'duckdb' && (
          <div className="conn-field conn-indent"><input aria-label="Data table name" value={draft.destination.table} onChange={(e) => set({ destination: { kind: 'duckdb', table: e.target.value } })} /></div>
        )}
      </fieldset>

      <fieldset className="conn-group">
        <legend>Refresh</legend>
        <div className="conn-field conn-field--inline">
          <select aria-label="Refresh" value={draft.refresh.mode} onChange={(e) => set({ refresh: e.target.value === 'interval' ? { mode: 'interval', minutes: draft.refresh.minutes ?? 60 } : { mode: e.target.value as 'manual' | 'open' } })}>
            <option value="manual">Only when I refresh</option>
            <option value="open">When the workbook opens</option>
            <option value="interval">Every N minutes while open</option>
          </select>
          {draft.refresh.mode === 'interval' && (
            <input aria-label="Minutes" type="number" min={MIN_INTERVAL_MINUTES} max={MAX_INTERVAL_MINUTES} value={draft.refresh.minutes ?? 60} onChange={(e) => set({ refresh: { mode: 'interval', minutes: Math.min(MAX_INTERVAL_MINUTES, Math.max(MIN_INTERVAL_MINUTES, Number(e.target.value) || 60)) } })} />
          )}
        </div>
      </fieldset>

      <label className="conn-field"><span>Name</span><input placeholder={suggestName(draft.kind, s)} value={draft.name} onChange={(e) => set({ name: e.target.value })} /></label>

      {error && <div className="conn-item__error" role="alert">{error}</div>}
      <div className="conn-bar">
        <button type="button" onClick={() => void runPreview()} disabled={previewing}>{previewing ? 'Loading preview…' : 'Preview'}</button>
        <span className="conn-spacer" />
        <button type="button" onClick={() => controller.openPanel({ mode: 'list' })}>Cancel</button>
        <button type="button" onClick={() => void save(false)}>Save</button>
        <button type="submit" className="conn-primary">Save &amp; Load</button>
      </div>

      {shown && (
        <div className="conn-preview">
          <div className="conn-item__meta">First {shown.rows.length} rows{preview?.truncated ? ' (more when loaded)' : ''}, {shown.columns.length} columns. Change a column's type if it was detected wrongly.</div>
          <div className="conn-preview__scroll">
            <table>
              <thead>
                <tr>{shown.columns.map((column) => (
                  <th key={column.name}>
                    <div className="conn-preview__name" title={column.name}>{column.name}</div>
                    <select aria-label={`Type of ${column.name}`} value={column.type} onChange={(e) => setType(column, e.target.value as ColumnType)}>
                      {(Object.keys(TYPE_LABELS) as ColumnType[]).map((type) => <option key={type} value={type}>{TYPE_LABELS[type]}</option>)}
                    </select>
                  </th>
                ))}</tr>
              </thead>
              <tbody>
                {shown.rows.map((row, r) => (
                  <tr key={r}>{shown.columns.map((column, c) => <td key={c} className={typeof row[c] === 'number' ? 'conn-num' : undefined}>{previewText(row[c] ?? null, column.type)}</td>)}</tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}
    </form>
  )
}
