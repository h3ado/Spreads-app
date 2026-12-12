/**
 * The Cell History side panel: every change to the active cell, newest first.
 * Click an entry for its before/after and "Restore this value".
 */
import { useSyncExternalStore } from 'react'
import type { HistoryController, HistoryEntry } from '../controller'

const KIND: Record<string, string> = { value: 'Value', formula: 'Formula', format: 'Format', clear: 'Cleared' }

export function when(time: number, now = Date.now()): string {
  const seconds = Math.round((now - time) / 1000)
  if (seconds < 60) return 'just now'
  if (seconds < 3600) return `${Math.round(seconds / 60)} min ago`
  const date = new Date(time)
  const today = new Date(now)
  if (date.toDateString() === today.toDateString()) return date.toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' })
  return date.toLocaleString([], { month: 'short', day: 'numeric', hour: '2-digit', minute: '2-digit' })
}

export function Who({ author }: { author: HistoryEntry['author'] }) {
  if (!author) return null
  return (
    <span className="hi-who">
      <span className="hi-dot" style={{ background: /^#[0-9a-f]{6}$/i.test(author.color) ? author.color : '#888888' }} />
      {author.name}
    </span>
  )
}

const shown = (text: string) => (text === '' ? <em className="hi-muted">empty</em> : text)

function Detail({ controller, entry, shared }: { controller: HistoryController; entry: HistoryEntry; shared: boolean }) {
  const editable = controller.canEdit()
  const sharedFormula = (value: HistoryEntry['restore']) => value?.f === '=(shared formula)'
  return (
    <div className="hi-detail">
      <div className="hi-detail__grid">
        <span className="hi-muted">{shared ? 'Before' : 'In that version'}</span>
        <code>{shown(shared ? entry.before : entry.before)}</code>
        <span className="hi-muted">{shared ? 'After' : 'Next'}</span>
        <code>{shown(entry.after)}</code>
        {entry.then ? <><span className="hi-muted">Address then</span><span>{entry.then}</span></> : null}
      </div>
      <div className="hi-detail__buttons">
        {shared && entry.restoreBefore !== undefined ? (
          <button type="button" disabled={!editable || sharedFormula(entry.restoreBefore)} onClick={() => void controller.restore(entry.restoreBefore ?? null)} title="Write the value the cell had before this change (one undo step)">Restore value before</button>
        ) : null}
        <button type="button" className="hi-primary" disabled={!editable || sharedFormula(entry.restore)} onClick={() => void controller.restore(entry.restore)} title="Write this value into the cell (one undo step)">Restore this value</button>
      </div>
      {!editable ? <div className="hi-muted hi-small">You can view this workbook but not edit it.</div> : null}
    </div>
  )
}

export function CellHistoryPanel({ controller }: { controller: HistoryController }) {
  useSyncExternalStore(controller.subscribe, controller.getVersion)
  if (controller.panel !== 'cell') return null
  const state = controller.cell
  const target = state.target
  return (
    <div className="hi-panel" role="complementary" aria-label="Cell History">
      <div className="hi-head">
        <span>Cell History</span>
        {target ? <span className="hi-muted">{target.sheetName}!{target.address}</span> : null}
        <button type="button" className="hi-close" onClick={() => controller.close()} aria-label="Close">×</button>
      </div>
      <div className="hi-sub hi-muted">{state.shared ? 'Changes by everyone on this shared workbook, from the server’s change journal.' : 'The cell’s value in each saved version on this device.'}</div>
      <div className="hi-list" role="list">
        {state.loading ? <div className="hi-empty">Loading…</div> : null}
        {state.error ? <div className="hi-empty hi-error">{state.error}</div> : null}
        {!target && !state.loading ? <div className="hi-empty">Select a cell.</div> : null}
        {target && !state.loading && !state.error && !state.entries.length ? <div className="hi-empty">No changes recorded for this cell.</div> : null}
        {state.entries.map((entry) => {
          const selected = entry.id === state.selected
          return (
            <div key={entry.id} role="listitem" className={`hi-entry${selected ? ' hi-entry--selected' : ''}`} onClick={() => controller.select(entry.id)}>
              <div className="hi-entry__top">
                <span className="hi-time" title={new Date(entry.time).toLocaleString()}>{when(entry.time)}</span>
                <Who author={entry.author} />
                <span className={`hi-kind hi-kind--${entry.kind}`}>{KIND[entry.kind] ?? entry.kind}</span>
              </div>
              <div className="hi-entry__change">
                {state.shared ? <><span className="hi-old">{entry.before || '∅'}</span> → <span>{entry.after || '∅'}</span></> : <span>{entry.before || '∅'}</span>}
                {entry.then ? <span className="hi-muted"> (was {entry.then})</span> : null}
              </div>
              {selected ? <Detail controller={controller} entry={entry} shared={state.shared} /> : null}
            </div>
          )
        })}
      </div>
      {state.footer ? <div className="hi-foot hi-muted">{state.footer}</div> : null}
    </div>
  )
}
