import { useCallback, useEffect, useId, useRef, useState } from 'react'
import { saveFileAs } from '../../app/files'
import { useEscapeToClose } from '../../app/use-escape'
import { diagnostics, type LogEntry } from '..'
import { environmentInfo, featuresInfo, settingsInfo } from '../env'
import { APP_VERSION } from '../log'
import type { ReportTab } from '../open'
import { buildReport, buildReportZip, buildSummary, DEFAULT_CHOICES, type ReportChoices, reportFileName } from '../report'
import './diagnostics.css'

/**
 * Help → Report a Problem / Error Log. Builds a report file on this computer (nothing is sent
 * anywhere) and shows the local error log with Clear log. A lazy chunk: the app shell loads it
 * the first time it opens.
 */
export default function ReportDialog({ initialTab = 'report', onClose, workbookBytes, onSaved }: {
  initialTab?: ReportTab
  onClose: () => void
  /** A copy of the open workbook as a .sheet file; absent when there is none (the error screen). */
  workbookBytes?: () => Promise<Uint8Array>
  /** Told after the report file was written. */
  onSaved?: (name: string) => void
}) {
  const [tab, setTab] = useState<ReportTab>(initialTab)
  const [entries, setEntries] = useState<LogEntry[] | null>(null)
  const [whatHappened, setWhatHappened] = useState('')
  const [steps, setSteps] = useState('')
  const [choices, setChoices] = useState<ReportChoices>({ ...DEFAULT_CHOICES })
  const [showErrors, setShowErrors] = useState(false)
  const [busy, setBusy] = useState(false)
  const [message, setMessage] = useState<{ kind: 'info' | 'error'; text: string } | null>(null)
  const dialogRef = useRef<HTMLDivElement>(null)
  const id = useId()

  const reload = useCallback(() => {
    void diagnostics.entries().then((list) => setEntries([...list].sort((a, b) => a.time - b.time)), () => setEntries([]))
  }, [])

  useEffect(() => {
    diagnostics.markSeen()
    reload()
    return diagnostics.subscribe(() => {
      diagnostics.markSeen()
      reload()
    })
  }, [reload])

  useEscapeToClose(onClose)

  // Focus starts inside, after the click or key press that opened the dialog has finished; it goes back where it was on close.
  useEffect(() => {
    const before = document.activeElement as HTMLElement | null
    const focus = () => {
      const root = dialogRef.current
      if (!root || root.contains(document.activeElement)) return
      (root.querySelector<HTMLElement>('[data-autofocus]:not([disabled])') ?? root.querySelector<HTMLElement>('[role=tab][aria-selected=true]'))?.focus()
    }
    focus()
    const timers = [30, 150].map((ms) => setTimeout(focus, ms))
    return () => {
      timers.forEach(clearTimeout)
      if (before?.isConnected && before !== document.body) before.focus()
    }
  }, [])

  // Tab and Shift+Tab stay inside the dialog.
  const onKeyDown = (event: React.KeyboardEvent) => {
    if (event.key !== 'Tab') return
    const items = [...(dialogRef.current?.querySelectorAll<HTMLElement>('button:not([disabled]), input:not([disabled]), textarea, summary, [tabindex="0"]') ?? [])].filter((el) => el.offsetParent !== null)
    if (!items.length) return
    const first = items[0]
    const last = items[items.length - 1]
    if (event.shiftKey && document.activeElement === first) {
      event.preventDefault()
      last.focus()
    } else if (!event.shiftKey && document.activeElement === last) {
      event.preventDefault()
      first.focus()
    }
  }

  const errorCount = entries?.length ?? 0
  const toggle = (key: keyof ReportChoices) => setChoices((c) => ({ ...c, [key]: !c[key] }))

  const saveReport = async () => {
    setBusy(true)
    setMessage(null)
    try {
      const created = new Date()
      const list = await diagnostics.entries()
      const report = buildReport({
        createdAt: created.getTime(),
        appVersion: APP_VERSION,
        whatHappened,
        steps,
        choices,
        environment: choices.environment ? await environmentInfo() : {},
        errors: list,
        droppedErrors: diagnostics.dropped(),
        settings: choices.settings ? settingsInfo() : {},
        features: choices.features ? featuresInfo() : {},
      })
      const workbook = choices.workbook && workbookBytes ? await workbookBytes() : null
      const bytes = await buildReportZip(report, workbook)
      const saved = await saveFileAs(reportFileName(created), bytes, 'zip')
      if (saved) {
        setMessage({ kind: 'info', text: `Saved ${saved.name}. Nothing was sent anywhere.` })
        onSaved?.(saved.name)
      }
    } catch (error) {
      setMessage({ kind: 'error', text: `Could not save the report: ${error instanceof Error ? error.message : String(error)}` })
    } finally {
      setBusy(false)
    }
  }

  const copySummary = async () => {
    try {
      const text = buildSummary({ appVersion: APP_VERSION, userAgent: navigator.userAgent, platform: navigator.platform, errors: await diagnostics.entries() })
      await navigator.clipboard.writeText(text)
      setMessage({ kind: 'info', text: 'Summary copied to the clipboard.' })
    } catch {
      setMessage({ kind: 'error', text: 'The clipboard is not available here.' })
    }
  }

  const clearLog = async () => {
    await diagnostics.clear()
    reload()
    setMessage({ kind: 'info', text: 'The error log is empty.' })
  }

  return (
    <div className="dg-overlay" role="presentation" onMouseDown={(event) => { if (event.target === event.currentTarget) onClose() }}>
      <div ref={dialogRef} className="dg-dialog" role="dialog" aria-modal="true" aria-labelledby={`${id}-title`} onKeyDown={onKeyDown}>
        <div className="dg-head">
          <h2 id={`${id}-title`}>Report a Problem</h2>
          <button type="button" className="dg-close" aria-label="Close" onClick={onClose}>✕</button>
        </div>
        <div className="dg-tabs" role="tablist" aria-label="Report a Problem">
          <button type="button" role="tab" id={`${id}-tab-report`} aria-selected={tab === 'report'} aria-controls={`${id}-panel`} onClick={() => setTab('report')}>Report</button>
          <button type="button" role="tab" id={`${id}-tab-log`} aria-selected={tab === 'log'} aria-controls={`${id}-panel`} onClick={() => setTab('log')}>Error log ({errorCount})</button>
        </div>
        <div className="dg-body" id={`${id}-panel`} role="tabpanel" aria-labelledby={`${id}-tab-${tab}`}>
          {tab === 'report' ? (
            <>
              <p className="dg-note">Nothing is sent anywhere. Save a report file, look inside if you like, then decide what to do with it.</p>
              <label className="dg-field">
                <span>What happened? (optional)</span>
                <textarea data-autofocus rows={3} value={whatHappened} onChange={(e) => setWhatHappened(e.target.value)} />
              </label>
              <label className="dg-field">
                <span>Steps to reproduce (optional)</span>
                <textarea rows={3} value={steps} onChange={(e) => setSteps(e.target.value)} placeholder={'1. …\n2. …'} />
              </label>
              <fieldset className="dg-include">
                <legend>Include</legend>
                <label><input type="checkbox" checked={choices.environment} onChange={() => toggle('environment')} /> App, browser and system information</label>
                <div className="dg-row">
                  <label><input type="checkbox" checked={choices.errors} onChange={() => toggle('errors')} /> Recent errors ({errorCount})</label>
                  <button type="button" className="dg-link" aria-expanded={showErrors} disabled={!errorCount} onClick={() => setShowErrors((v) => !v)}>{showErrors ? 'Hide' : 'View'}</button>
                </div>
                {showErrors && <ErrorList entries={entries ?? []} compact />}
                <label><input type="checkbox" checked={choices.settings} onChange={() => toggle('settings')} /> Settings (Customise preferences)</label>
                <label><input type="checkbox" checked={choices.features} onChange={() => toggle('features')} /> Installed features and flags</label>
                <label className={choices.workbook ? 'dg-warn-on' : undefined}>
                  <input type="checkbox" checked={choices.workbook} disabled={!workbookBytes} onChange={() => toggle('workbook')} aria-describedby={`${id}-wb-warning`} /> A copy of the current workbook
                </label>
                <p id={`${id}-wb-warning`} className={`dg-warning${choices.workbook ? ' dg-warning--on' : ''}`}>
                  {workbookBytes
                    ? 'Off by default. The copy contains your data: every cell, formula and sheet name. Only include it if you are happy for whoever gets the report to see it.'
                    : 'Not available: no workbook is open.'}
                </p>
              </fieldset>
            </>
          ) : (
            <>
              <p className="dg-note">Errors this app logged on this computer, newest last. Messages are cleaned of file paths, addresses, numbers and quoted text before they are stored.</p>
              {entries === null ? <p>Loading…</p> : entries.length ? <ErrorList entries={entries} /> : <p className="dg-empty">No errors logged.</p>}
            </>
          )}
          <p className={`dg-message${message?.kind === 'error' ? ' dg-message--error' : ''}`} role="status">{message?.text}</p>
        </div>
        <div className="dg-foot">
          {tab === 'report' ? (
            <>
              <button type="button" onClick={() => void copySummary()}>Copy summary</button>
              <button type="button" className="dg-primary" disabled={busy} onClick={() => void saveReport()}>{busy ? 'Saving…' : 'Save report…'}</button>
            </>
          ) : (
            <button type="button" data-autofocus={initialTab === 'log' ? true : undefined} disabled={!errorCount} onClick={() => void clearLog()}>Clear log</button>
          )}
          <button type="button" onClick={onClose}>Close</button>
        </div>
      </div>
    </div>
  )
}

function ErrorList({ entries, compact = false }: { entries: readonly LogEntry[]; compact?: boolean }) {
  const shown = compact ? entries.slice(-20) : entries
  return (
    <ol className={`dg-errors${compact ? ' dg-errors--compact' : ''}`} aria-label="Logged errors">
      {[...shown].reverse().map((entry, i) => (
        <li key={entry.id ?? `${entry.time}-${i}`} className="dg-error">
          <div className="dg-error__line">
            <time dateTime={new Date(entry.time).toISOString()}>{new Date(entry.time).toLocaleString()}</time>
            <span className="dg-kind">{entry.kind}</span>
            {entry.count > 1 && <span className="dg-count">×{entry.count}</span>}
            <span className="dg-error__message">{entry.message}</span>
          </div>
          {!compact && (entry.stack || entry.context) && (
            <details>
              <summary>Details</summary>
              {entry.context && <p className="dg-context">{entry.context} · version {entry.version}</p>}
              {entry.stack && <pre>{entry.stack}</pre>}
            </details>
          )}
        </li>
      ))}
    </ol>
  )
}
