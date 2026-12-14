/**
 * The Schedules dialog (Data › Automate › Schedules…, lazy chunk): every scheduled connection,
 * query and pivot table with its next and last run, pause/resume, run now, edit and remove,
 * and a form to schedule another item.
 */
import { useEffect, useState, useSyncExternalStore } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { useEscapeToClose } from '../../app/use-escape'
import { describeSchedule, type ItemKind, KIND_LABEL, MAX_MINUTES, MIN_MINUTES, type Schedule, type ScheduleMode } from '../model'
import type { ScheduledRow, ScheduleService } from '../service'
import './automate.css'

export class SchedulesDialogHost {
  private root: Root | null = null
  private element: HTMLElement | null = null
  private open = false
  private version = 0
  private readonly listeners = new Set<() => void>()
  /** Focus to give back when the dialog closes. */
  private returnFocus: HTMLElement | null = null

  constructor(readonly service: ScheduleService) {}

  readonly subscribe = (listener: () => void) => {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  readonly getVersion = () => this.version

  private changed(): void {
    this.version++
    for (const listener of [...this.listeners]) listener()
  }

  isOpen(): boolean {
    return this.open
  }

  show(): void {
    if (!this.root) {
      this.element = document.createElement('div')
      document.body.appendChild(this.element)
      this.root = createRoot(this.element)
      this.root.render(<Host host={this} />)
    }
    if (!this.open) this.returnFocus = document.activeElement instanceof HTMLElement ? document.activeElement : null
    this.open = true
    this.changed()
  }

  close(): void {
    this.open = false
    this.changed()
    this.returnFocus?.focus?.()
    this.returnFocus = null
  }

  dispose(): void {
    const root = this.root
    this.root = null
    if (root) queueMicrotask(() => root.unmount())
    this.element?.remove()
  }
}

function Host({ host }: { host: SchedulesDialogHost }) {
  useSyncExternalStore(host.subscribe, host.getVersion)
  return host.isOpen() ? <SchedulesDialog host={host} /> : null
}

const when = (ms: number | null) => (ms === null ? '—' : new Date(ms).toLocaleString(undefined, { dateStyle: 'medium', timeStyle: 'short' }))

interface Draft {
  key: string
  mode: ScheduleMode
  minutes: number
  time: string
  catchUp: boolean
}

const emptyDraft = (key = ''): Draft => ({ key, mode: 'interval', minutes: 60, time: '09:00', catchUp: true })

function draftOf(row: ScheduledRow): Draft {
  return { key: row.key, mode: row.schedule.mode, minutes: row.schedule.minutes ?? 60, time: row.schedule.time ?? '09:00', catchUp: row.schedule.catchUp !== false }
}

function scheduleOf(draft: Draft, paused: boolean): Schedule | string {
  const base: Schedule = { mode: draft.mode }
  if (draft.mode === 'interval') {
    if (!(Number.isInteger(draft.minutes) && draft.minutes >= MIN_MINUTES && draft.minutes <= MAX_MINUTES)) return `Minutes must be a whole number from ${MIN_MINUTES} to ${MAX_MINUTES}.`
    base.minutes = draft.minutes
  } else if (draft.mode === 'daily' || draft.mode === 'weekdays') {
    if (!/^([01]\d|2[0-3]):[0-5]\d$/.test(draft.time)) return 'Choose a time such as 09:00.'
    base.time = draft.time
  }
  if (!draft.catchUp && draft.mode !== 'open') base.catchUp = false
  if (paused) base.paused = true
  return base
}

function SchedulesDialog({ host }: { host: SchedulesDialogHost }) {
  const service = host.service
  useSyncExternalStore(service.subscribe, service.getVersion)
  // Times shown ("next run") move on by themselves: redraw every 30 s while open.
  const [, tick] = useState(0)
  useEffect(() => {
    const timer = window.setInterval(() => tick((n) => n + 1), 30_000)
    return () => window.clearInterval(timer)
  }, [])
  const rows = service.rows()
  const items = service.items()
  const unscheduled = items.filter((item) => !item.schedule)
  const [draft, setDraft] = useState<Draft>(() => emptyDraft())
  const [editing, setEditing] = useState<string | null>(null)
  const [message, setMessage] = useState<{ text: string; tone: 'info' | 'error' } | null>(null)
  useEscapeToClose(() => host.close())
  const blocked = service.blocked()
  const awaiting = service.awaitingConsent()

  const choices = editing ? items.filter((item) => item.key === editing) : unscheduled
  const selectedKey = draft.key && choices.some((item) => item.key === draft.key) ? draft.key : choices[0]?.key ?? ''

  const save = () => {
    if (!selectedKey) return
    const row = rows.find((r) => r.key === selectedKey)
    const schedule = scheduleOf(draft, !!row?.schedule.paused)
    if (typeof schedule === 'string') {
      setMessage({ text: schedule, tone: 'error' })
      return
    }
    service.setSchedule(selectedKey, schedule)
    const name = items.find((item) => item.key === selectedKey)?.name ?? ''
    setMessage({ text: `${name}: ${describeSchedule(schedule)}.`, tone: 'info' })
    setEditing(null)
    setDraft(emptyDraft())
  }

  const runNow = (row: ScheduledRow) => {
    setMessage({ text: `Refreshing ${row.name}…`, tone: 'info' })
    void service.runNow(row.key).then((ok) => setMessage({ text: ok ? `Refreshed ${row.name}.` : `${row.name} could not be refreshed. See Data › Queries & Connections for the reason.`, tone: ok ? 'info' : 'error' }))
  }

  return (
    <div className="au-overlay" role="presentation" onMouseDown={(event) => event.target === event.currentTarget && host.close()}>
      <div className="au-dialog" role="dialog" aria-modal="true" aria-labelledby="au-schedules-title">
        <div className="au-head">
          <h2 id="au-schedules-title">Schedules</h2>
          <button type="button" className="au-close" aria-label="Close" onClick={() => host.close()}>×</button>
        </div>
        <div className="au-body">
          {blocked && (
            <div className="au-banner" role="status">
              <p>{awaiting ? 'Scheduled refresh paused until you allow it. This workbook was not started here, and refreshing runs on this computer with your data sources.' : 'Schedules start once you save one here.'}</p>
              {awaiting && <button type="button" className="au-primary" onClick={() => service.allow()}>Allow refresh</button>}
            </div>
          )}
          {rows.length ? (
            <table className="au-table" aria-label="Scheduled items">
              <thead>
                <tr><th scope="col">Item</th><th scope="col">Type</th><th scope="col">Schedule</th><th scope="col">Next run</th><th scope="col">Last run</th><th scope="col">Actions</th></tr>
              </thead>
              <tbody>
                {rows.map((row) => (
                  <tr key={row.key} data-schedule={row.key}>
                    <td>{row.name}</td>
                    <td>{KIND_LABEL[row.kind]}</td>
                    <td>{describeSchedule(row.schedule)}{row.schedule.paused ? ' (paused)' : ''}{row.fromConnection ? <span className="au-muted"> · connection setting</span> : null}</td>
                    <td>{row.running ? 'Running…' : row.schedule.paused ? 'Paused' : row.blocked ? 'Waiting for you' : row.schedule.mode === 'open' ? 'Next time it opens' : when(row.nextRun)}</td>
                    <td>
                      {when(row.lastRun)}
                      {row.lastResult === 'ok' && <span className="au-ok"> · OK</span>}
                      {row.lastResult === 'error' && <span className="au-error"> · Failed</span>}
                    </td>
                    <td>
                      <div className="au-actions">
                        <button type="button" onClick={() => service.setPaused(row.key, !row.schedule.paused)}>{row.schedule.paused ? 'Resume' : 'Pause'}</button>
                        <button type="button" disabled={row.running} onClick={() => runNow(row)}>Run now</button>
                        <button type="button" onClick={() => { setEditing(row.key); setDraft(draftOf(row)); setMessage(null) }}>Edit</button>
                        <button type="button" aria-label={`Remove the schedule of ${row.name}`} onClick={() => service.setSchedule(row.key, null)}>Remove</button>
                      </div>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          ) : <p className="au-empty au-muted">Nothing is scheduled. Choose a connection, query or pivot table below.</p>}
          {row(rows, editing) && rows.find((r) => r.key === editing)?.fromConnection && (
            <p className="au-muted">Saving here gives this connection its own schedule; its refresh setting in Data › Connections is then not used.</p>
          )}
          {choices.length ? (
            <form className="au-form" onSubmit={(event) => { event.preventDefault(); save() }}>
              <fieldset>
                <legend>{editing ? 'Change schedule' : 'Schedule an item'}</legend>
                <label className="au-field au-field--wide">
                  <span>Item</span>
                  <select value={selectedKey} disabled={!!editing} onChange={(event) => setDraft({ ...draft, key: event.target.value })}>
                    {choices.map((item) => <option key={item.key} value={item.key}>{KIND_LABEL[item.kind as ItemKind]}: {item.name}</option>)}
                  </select>
                </label>
                <label className="au-field">
                  <span>Refresh</span>
                  <select value={draft.mode} onChange={(event) => setDraft({ ...draft, mode: event.target.value as ScheduleMode })}>
                    <option value="interval">Every N minutes</option>
                    <option value="daily">Daily at</option>
                    <option value="weekdays">Weekdays at</option>
                    <option value="open">When the workbook opens</option>
                  </select>
                </label>
                {draft.mode === 'interval' && (
                  <label className="au-field">
                    <span>Minutes</span>
                    <input type="number" min={MIN_MINUTES} max={MAX_MINUTES} step={1} value={Number.isFinite(draft.minutes) ? draft.minutes : ''} onChange={(event) => setDraft({ ...draft, minutes: Number(event.target.value) })} />
                  </label>
                )}
                {(draft.mode === 'daily' || draft.mode === 'weekdays') && (
                  <label className="au-field">
                    <span>Time</span>
                    <input type="time" value={draft.time} onChange={(event) => setDraft({ ...draft, time: event.target.value })} />
                  </label>
                )}
                {draft.mode !== 'open' && (
                  <label className="au-check">
                    <input type="checkbox" checked={draft.catchUp} onChange={(event) => setDraft({ ...draft, catchUp: event.target.checked })} />
                    <span>If a run was missed while closed, run once on open</span>
                  </label>
                )}
                <button type="submit" className="au-primary">{editing ? 'Save' : 'Add schedule'}</button>
                {editing && <button type="button" onClick={() => { setEditing(null); setDraft(emptyDraft()) }}>Cancel edit</button>}
              </fieldset>
            </form>
          ) : !items.length ? <p className="au-muted">This workbook has no data connections, queries or pivot tables to schedule.</p> : null}
          {message && <p className={`au-message${message.tone === 'error' ? ' au-error' : ''}`} role="status">{message.text}</p>}
          <p className="au-muted au-message">Schedules run while this workbook is open{typeof (window as { desktop?: unknown }).desktop === 'object' ? ', also when the window is in the background' : ' (a hidden browser tab runs what fell due when you return to it)'}. A run missed while the app was closed runs once when it opens again.</p>
        </div>
        <div className="au-foot">
          <button type="button" onClick={() => host.close()}>Close</button>
        </div>
      </div>
    </div>
  )
}

function row(rows: ScheduledRow[], key: string | null): ScheduledRow | null {
  return key ? rows.find((r) => r.key === key) ?? null : null
}
