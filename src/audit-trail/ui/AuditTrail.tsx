/**
 * The audit trail's UI: the Audit Trail side panel (sign-offs with Verify, tracking settings,
 * the input change log with filters, the change report), the Sign Off dialog and the
 * non-blocking "Why did this change?" bar. Everything from a workbook (sheet names, values,
 * names, notes, reasons) is rendered as text by React; nothing here renders HTML from data.
 */
import { useEffect, useId, useMemo, useState, useSyncExternalStore } from 'react'
import { useEscapeToClose } from '../../app/use-escape'
import { type AskReason, chains, filterRows, isTracking, type LogRow, ROLE_LABEL, ROLES, type Role, showValue, signOffList, STATUS_LABEL } from '../model'
import type { AuditTrailController } from '../runtime'
import { signedLabel } from '../signoff'

export const DISCLAIMER = 'Recorded on this computer; not a legal e-signature.'
const LIST_MAX = 300
const when = (time: number) => new Date(time).toLocaleString()

export function AuditUi({ controller }: { controller: AuditTrailController }) {
  useSyncExternalStore(controller.subscribe, controller.getVersion)
  return (
    <>
      {controller.panel ? <AuditPanel controller={controller} /> : null}
      {controller.signOffOpen ? <SignOffDialog controller={controller} /> : null}
      {controller.reason ? <ReasonBar controller={controller} /> : null}
    </>
  )
}

function Message({ controller }: { controller: AuditTrailController }) {
  const message = controller.message
  return (
    <p className={`at-message${message?.kind === 'error' ? ' at-message--error' : ''}`} role={message?.kind === 'error' ? 'alert' : 'status'}>
      {message?.text ?? ''}
    </p>
  )
}

// ------------------------------------------------------------------ Sign Off dialog

function SignOffDialog({ controller }: { controller: AuditTrailController }) {
  const titleId = useId()
  const close = () => controller.closeSignOff()
  useEscapeToClose(close)
  const [label, setLabel] = useState(() => signedLabel(controller.docName()))
  const [reviewer, setReviewer] = useState(() => controller.suggestedReviewer())
  const latest = signOffList(controller.state()).at(-1)
  const [role, setRole] = useState<Role>(() => (latest ? ROLES[Math.min(ROLES.indexOf(latest.role) + 1, ROLES.length - 1)] : 'preparer'))
  const [note, setNote] = useState('')
  const submit = (event: React.FormEvent) => {
    event.preventDefault()
    void controller.signOff({ label, reviewer, role, note })
  }
  return (
    <div className="at-overlay" role="presentation" onMouseDown={(event) => event.target === event.currentTarget && close()}>
      <div className="at-dialog" role="dialog" aria-modal="true" aria-labelledby={titleId} aria-busy={controller.busy || undefined}>
        <div className="at-head">
          <h2 id={titleId}>Sign Off</h2>
          <button type="button" className="at-close" aria-label="Close" onClick={close}>×</button>
        </div>
        <form onSubmit={submit}>
          <div className="at-body">
            <p className="at-muted">Saves the workbook as it is now as a pinned, named version in Version History (never thinned, backed up with your other versions), with your name, role, a note, the time and a SHA-256 of the file.</p>
            <label className="at-field">Version name
              <input value={label} onChange={(e) => setLabel(e.target.value)} maxLength={200} />
            </label>
            <label className="at-field">Reviewer name
              <input value={reviewer} onChange={(e) => setReviewer(e.target.value)} maxLength={100} required autoFocus />
            </label>
            <label className="at-field">Role
              <select value={role} onChange={(e) => setRole(e.target.value as Role)}>
                {ROLES.map((r) => <option key={r} value={r}>{ROLE_LABEL[r]}</option>)}
              </select>
            </label>
            <label className="at-field">Note
              <textarea value={note} onChange={(e) => setNote(e.target.value)} rows={3} maxLength={2000} />
            </label>
            <p className="at-disclaimer"><strong>{DISCLAIMER}</strong> It records who said they signed, not a verified identity.</p>
            <Message controller={controller} />
          </div>
          <div className="at-foot">
            <button type="submit" className="at-primary" disabled={controller.busy || !reviewer.trim()}>Sign Off</button>
            <button type="button" onClick={close}>Cancel</button>
          </div>
        </form>
      </div>
    </div>
  )
}

// ------------------------------------------------------------------ reason bar

function ReasonBar({ controller }: { controller: AuditTrailController }) {
  const reason = controller.reason!
  const [text, setText] = useState('')
  const inputId = useId()
  useEffect(() => setText(''), [reason.edit.id])
  const first = reason.edit.cells[0]
  const what = `${reason.edit.sheetName}!${first.a1}: ${showValue(first.old)} → ${first.newFormula ?? showValue(first.new)}${reason.edit.cells.length > 1 || reason.edit.more ? ` (+${reason.edit.cells.length - 1 + (reason.edit.more ?? 0)} more)` : ''}`
  return (
    <form className="at-reason" role="region" aria-label="Reason for the input change" onSubmit={(e) => { e.preventDefault(); controller.attachReason(reason.edit.id, text) }}>
      <label htmlFor={inputId} className="at-reason__label">Why did this change? <span className="at-muted">(optional) · {what}</span></label>
      <input id={inputId} value={text} onChange={(e) => setText(e.target.value)} maxLength={2000} placeholder="Reason" onKeyDown={(e) => { if (e.key === 'Escape') controller.dismissReason() }} />
      <button type="submit" disabled={!text.trim()}>Save reason</button>
      <button type="button" className="at-close" aria-label="Dismiss" onClick={() => controller.dismissReason()}>×</button>
    </form>
  )
}

// ------------------------------------------------------------------ panel

function AuditPanel({ controller }: { controller: AuditTrailController }) {
  const state = controller.state()
  const signoffs = signOffList(state)
  const tracking = isTracking(state)
  const rows = controller.rows()
  const [sheet, setSheet] = useState('')
  const [who, setWho] = useState('')
  const [from, setFrom] = useState('')
  const [to, setTo] = useState('')
  const [text, setText] = useState('')
  const [reportFrom, setReportFrom] = useState('')
  const [reportTo, setReportTo] = useState('now')
  const [notebook, setNotebook] = useState(false)
  const [outputs, setOutputs] = useState(state.settings.keyOutputs.join(', '))
  useEffect(() => setOutputs(state.settings.keyOutputs.join(', ')), [state.settings.keyOutputs])
  useEffect(() => {
    if (!reportFrom && signoffs.length) setReportFrom(signoffs[0].id)
  }, [reportFrom, signoffs])
  const sheets = useMemo(() => [...new Map(rows.map((r) => [r.sheetId, r.sheetName])).entries()], [rows])
  const people = useMemo(() => [...new Set(rows.map((r) => r.who.name))], [rows])
  const shown = filterRows(rows, {
    sheetId: sheet || undefined, who: who || undefined, text,
    from: from ? new Date(`${from}T00:00`).getTime() : undefined, to: to ? new Date(`${to}T23:59:59.999`).getTime() : undefined,
  })
  const counts = Object.values(state.counts).flatMap((c) => Object.entries(c.sheets).map(([id, s]) => ({ id, ...s, who: c.who.name })))
  const chainOf = new Map(chains(state).flatMap((group, i) => group.map((s) => [s.id, i + 1])))
  const ask = state.settings.ask

  return (
    <div className="at-panel" role="complementary" aria-label="Audit Trail">
      <div className="at-head">
        <h2>Audit Trail</h2>
        <button type="button" className="at-close" aria-label="Close" onClick={() => controller.closePanel()}>×</button>
      </div>
      <div className="at-scroll">
        <p className="at-disclaimer">{DISCLAIMER}</p>
        <Message controller={controller} />

        <section aria-labelledby="at-signoffs">
          <div className="at-row">
            <h3 id="at-signoffs">Sign-offs</h3>
            <button type="button" className="at-primary at-push" onClick={() => controller.openSignOff()}>Sign Off…</button>
          </div>
          {!signoffs.length ? <p className="at-muted">No sign-offs yet. Sign Off saves this workbook as a pinned version with your name and role.</p> : (
            <ul className="at-list" aria-label="Sign-offs">
              {[...signoffs].reverse().map((s) => {
                const status = controller.statusOf(s)
                const check = controller.checks.get(s.id)
                return (
                  <li key={s.id} className="at-signoff" data-testid="at-signoff" data-status={status}>
                    <div className="at-row">
                      <strong>{s.label}</strong>
                      <span className={`at-badge at-badge--${status}`}>{STATUS_LABEL[status]}</span>
                    </div>
                    <div className="at-muted">{ROLE_LABEL[s.role]} · {s.reviewer} · {when(s.at)} · chain {chainOf.get(s.id)}</div>
                    <div className="at-muted at-hash" title={`File SHA-256 ${s.sha256}\nContent SHA-256 ${s.contentSha}`}>SHA-256 {s.sha256.slice(0, 16)}…{check?.result === 'missing' ? ' · signed version not on this computer' : ''}</div>
                    {s.note ? <div className="at-note">{s.note}</div> : null}
                    <button type="button" onClick={() => void controller.verify(s.id)} aria-label={`Verify ${s.label} (${ROLE_LABEL[s.role]})`}>Verify</button>
                  </li>
                )
              })}
            </ul>
          )}
        </section>

        <section aria-labelledby="at-tracking">
          <h3 id="at-tracking">Input change log</h3>
          <label className="at-check">
            <input type="checkbox" checked={tracking} onChange={(e) => controller.setSettings({ tracking: e.target.checked })} />
            Log changes to input cells (on by default after the first sign-off)
          </label>
          <div className="at-row at-wrap">
            <label className="at-inline">Ask for a reason
              <select value={ask} onChange={(e) => controller.setSettings({ ask: e.target.value as AskReason })}>
                <option value="off">Off</option>
                <option value="ask">After every input change</option>
                <option value="material">For material changes</option>
              </select>
            </label>
            {ask === 'material' ? (
              <label className="at-inline">|Δ%| at least
                <input type="number" min={0} step={1} className="at-num" value={state.settings.materialPct} onChange={(e) => controller.setSettings({ materialPct: Math.max(0, Number(e.target.value) || 0) })} />
              </label>
            ) : null}
          </div>
          <div className="at-row at-wrap">
            <button type="button" onClick={() => controller.markSelection(true)}>Mark Selection as Input</button>
            <button type="button" onClick={() => controller.markSelection(false)}>Unmark</button>
          </div>
          <p className="at-muted">Inputs are typed constants that formulas read (directly or through a name), named and scenario inputs, blue input cells, and cells you mark. Formula and structure edits are counted, not listed.</p>
          {counts.length ? (
            <ul className="at-counts" aria-label="Formula and structure edits since the last sign-off">
              {counts.map((c) => <li key={`${c.who}-${c.id}`}>{c.name}: {c.formulas} formula edit{c.formulas === 1 ? '' : 's'}, {c.structure} structure change{c.structure === 1 ? '' : 's'} ({c.who})</li>)}
            </ul>
          ) : null}
          {state.archive ? <p className="at-muted">{state.archive.cells} older logged changes are compressed (counts per cell kept).</p> : null}

          <div className="at-filters" role="group" aria-label="Filter the log">
            <label className="at-inline">Sheet
              <select value={sheet} onChange={(e) => setSheet(e.target.value)}>
                <option value="">All</option>
                {sheets.map(([id, name]) => <option key={id} value={id}>{name}</option>)}
              </select>
            </label>
            <label className="at-inline">User
              <select value={who} onChange={(e) => setWho(e.target.value)}>
                <option value="">All</option>
                {people.map((p) => <option key={p} value={p}>{p}</option>)}
              </select>
            </label>
            <label className="at-inline">Logged from <input type="date" value={from} onChange={(e) => setFrom(e.target.value)} /></label>
            <label className="at-inline">Logged to <input type="date" value={to} onChange={(e) => setTo(e.target.value)} /></label>
            <label className="at-inline at-grow">Search <input type="search" value={text} onChange={(e) => setText(e.target.value)} /></label>
          </div>
          {!shown.length ? <p className="at-muted">{rows.length ? 'No logged changes match.' : tracking ? 'No input changes logged yet.' : 'Logging is off.'}</p> : (
            <table className="at-table" data-testid="at-log">
              <caption className="at-sr">Logged input changes, newest first</caption>
              <thead><tr><th scope="col">When</th><th scope="col">Cell</th><th scope="col">Change</th><th scope="col">Who</th><th scope="col">Reason</th></tr></thead>
              <tbody>
                {shown.slice(0, LIST_MAX).map((row, i) => <LogLine key={`${row.editId}-${row.a1}-${i}`} row={row} controller={controller} />)}
              </tbody>
            </table>
          )}
          {shown.length > LIST_MAX ? <p className="at-muted">Showing {LIST_MAX} of {shown.length}.</p> : null}
        </section>

        <section aria-labelledby="at-report">
          <h3 id="at-report">Change report</h3>
          <label className="at-field">Key outputs to report (cells or names, comma-separated)
            <input value={outputs} onChange={(e) => setOutputs(e.target.value)} onBlur={() => controller.setSettings({ keyOutputs: outputs.split(',').map((s) => s.trim()).filter(Boolean) })} placeholder="DCF_ValuePerShare, Model!B20" />
          </label>
          <div className="at-row at-wrap">
            <label className="at-inline">Report from
              <select value={reportFrom} onChange={(e) => setReportFrom(e.target.value)} disabled={!signoffs.length}>
                {signoffs.map((s) => <option key={s.id} value={s.id}>{s.label} ({ROLE_LABEL[s.role]}, {when(s.at)})</option>)}
              </select>
            </label>
            <label className="at-inline">Report to
              <select value={reportTo} onChange={(e) => setReportTo(e.target.value)} disabled={!signoffs.length}>
                <option value="now">Now</option>
                {signoffs.map((s) => <option key={s.id} value={s.id}>{s.label} ({ROLE_LABEL[s.role]}, {when(s.at)})</option>)}
              </select>
            </label>
          </div>
          <label className="at-check"><input type="checkbox" checked={notebook} onChange={(e) => setNotebook(e.target.checked)} /> Also add a notebook page</label>
          <div className="at-row at-wrap">
            <button type="button" className="at-primary" disabled={!signoffs.length || controller.busy} onClick={() => {
              controller.setSettings({ keyOutputs: outputs.split(',').map((s) => s.trim()).filter(Boolean) })
              void controller.createReport({ from: reportFrom, to: reportTo, notebook })
            }}>Create Change Report</button>
            <button type="button" disabled={!signoffs.length || controller.busy} onClick={() => void controller.createReport({ from: reportFrom, to: reportTo, notebook, pdf: true })}>Report as PDF…</button>
          </div>
          <p className="at-muted">Inputs changed (with who, when and why), formulas changed, structure, key outputs moved and the sign-off chain, on a new sheet (one undo step).</p>
        </section>
      </div>
    </div>
  )
}

function LogLine({ row, controller }: { row: LogRow; controller: AuditTrailController }) {
  const [editing, setEditing] = useState(false)
  const [text, setText] = useState(row.reason ?? '')
  return (
    <tr className={row.undone ? 'at-undone' : undefined}>
      <td>{when(row.at)}</td>
      <td><button type="button" className="at-link" onClick={() => controller.goTo(row)} aria-label={`Go to ${row.sheetName}!${row.a1}`}>{row.sheetName}!{row.a1}</button></td>
      <td>{showValue(row.old)} → {row.newFormula ?? showValue(row.new)}{row.undone ? ' (undone)' : ''}</td>
      <td>{row.who.name}</td>
      <td>
        {editing ? (
          <form onSubmit={(e) => { e.preventDefault(); controller.attachReason(row.editId, text); setEditing(false) }}>
            <input aria-label={`Reason for ${row.sheetName}!${row.a1}`} value={text} onChange={(e) => setText(e.target.value)} maxLength={2000} autoFocus />
          </form>
        ) : (
          <button type="button" className="at-link" onClick={() => setEditing(true)} aria-label={`${row.reason ? 'Edit' : 'Add'} reason for ${row.sheetName}!${row.a1}`}>{row.reason || 'Add reason'}</button>
        )}
      </td>
    </tr>
  )
}
