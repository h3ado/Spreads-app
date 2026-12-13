/**
 * The Check Accessibility panel (Excel's Accessibility pane): issues grouped by
 * severity, then by rule, with counts. Selecting an issue goes to its cells or
 * object and shows how to fix it, with a quick fix where one is safe. Fully
 * usable from the keyboard: every row is a button, Esc closes the panel and puts
 * focus back on the grid.
 */
import { useEffect, useId, useRef, useState, useSyncExternalStore } from 'react'
import { useEscapeToClose } from '../../app/use-escape'
import { type A11yIssue, RULES, type RuleId, type Severity, SEVERITY_ORDER } from '../model'
import { onSettings, readSettings, writeSettings } from '../settings'
import type { AccessibilityRuntime } from '../runtime'

const SEVERITY_LABEL: Record<Severity, string> = { error: 'Errors', warning: 'Warnings', tip: 'Tips' }
const SEVERITY_TONE: Record<Severity, string> = { error: 'ck-fail', warning: 'ck-warn', tip: 'ck-muted' }

function AltTextFix({ runtime, issue }: { runtime: AccessibilityRuntime; issue: A11yIssue }) {
  const [text, setText] = useState(() => runtime.altText(issue))
  const id = useId()
  const kind = issue.fix?.kind === 'altText' ? issue.fix.objectKind : 'object'
  return (
    <form className="a11y-fix" onSubmit={(event) => { event.preventDefault(); if (text.trim()) runtime.setAltText(issue, text) }}>
      <label htmlFor={id}>Alternative text for {issue.target}</label>
      <textarea
        id={id}
        rows={3}
        value={text}
        placeholder={kind === 'chart' ? 'e.g. Column chart: revenue rose every month from January to April' : `Describe the ${kind}`}
        onChange={(event) => setText(event.target.value)}
        onKeyDown={(event) => {
          // Enter saves (Shift+Enter for a new line); Esc is left for the panel.
          if (event.key === 'Enter' && !event.shiftKey) {
            event.preventDefault()
            if (text.trim()) runtime.setAltText(issue, text)
          }
          if (event.key !== 'Escape') event.stopPropagation()
        }}
      />
      <div className="a11y-fix__buttons">
        <button type="submit" className="ck-primary" disabled={!text.trim()}>Add alt text</button>
        <button type="button" onClick={() => runtime.setAltText(issue, '', true)}>Mark as decorative</button>
      </div>
    </form>
  )
}

function RenameFix({ runtime, issue }: { runtime: AccessibilityRuntime; issue: A11yIssue }) {
  const [name, setName] = useState('')
  const [error, setError] = useState<string | null>(null)
  const id = useId()
  return (
    <form className="a11y-fix" onSubmit={(event) => { event.preventDefault(); setError(runtime.renameSheet(issue, name)) }}>
      <label htmlFor={id}>New name for {issue.target}</label>
      <input id={id} value={name} onChange={(event) => setName(event.target.value)} onKeyDown={(event) => event.key !== 'Escape' && event.stopPropagation()} aria-invalid={!!error} aria-describedby={error ? `${id}-error` : undefined} />
      {error ? <span id={`${id}-error`} className="ck-fail" role="alert">{error}</span> : null}
      <div className="a11y-fix__buttons">
        <button type="submit" className="ck-primary" disabled={!name.trim()}>Rename sheet</button>
      </div>
    </form>
  )
}

function QuickFix({ runtime, issue }: { runtime: AccessibilityRuntime; issue: A11yIssue }) {
  const fix = issue.fix
  if (!fix) return null
  switch (fix.kind) {
    case 'altText': return <AltTextFix runtime={runtime} issue={issue} />
    case 'renameSheet': return <RenameFix runtime={runtime} issue={issue} />
    case 'unmerge': return <div className="a11y-fix__buttons"><button type="button" className="ck-primary" onClick={() => runtime.unmerge(issue)}>Unmerge</button></div>
    case 'fontColor': return (
      <div className="a11y-fix__buttons">
        <button type="button" className="ck-primary" onClick={() => runtime.setFontColor(issue, fix.color)}>
          <span className="a11y-swatch" style={{ background: fix.color }} aria-hidden="true" /> Use suggested colour {fix.color}
        </button>
      </div>
    )
  }
}

function IssueRow({ runtime, issue, open, toggle }: { runtime: AccessibilityRuntime; issue: A11yIssue; open: boolean; toggle: () => void }) {
  const detailId = useId()
  const sheet = runtime.sheetName(issue.sheetId)
  return (
    <li className={`a11y-issue${open ? ' a11y-issue--open' : ''}`}>
      <button
        type="button"
        className="a11y-issue__main"
        aria-expanded={open}
        aria-controls={open ? detailId : undefined}
        onClick={(event) => {
          const button = event.currentTarget
          runtime.reveal(issue)
          toggle()
          // Selecting cells or an object can pull focus to the grid; keep it in the panel, on the open issue's first field.
          requestAnimationFrame(() => {
            const field = button.parentElement?.querySelector<HTMLElement>('.a11y-issue__detail textarea, .a11y-issue__detail input')
            ;(field ?? button).focus()
          })
        }}
      >
        <span className="a11y-issue__target">{issue.target}</span>
        <span className="ck-muted"> · {sheet}</span>
      </button>
      {open ? (
        <div id={detailId} className="a11y-issue__detail">
          <p>{issue.message}</p>
          <p><strong>How to fix:</strong> {issue.howToFix}</p>
          <QuickFix runtime={runtime} issue={issue} />
        </div>
      ) : null}
    </li>
  )
}

export function A11yPanel({ runtime }: { runtime: AccessibilityRuntime }) {
  useSyncExternalStore(runtime.subscribe, runtime.getVersion)
  const [settings, setSettings] = useState(readSettings)
  const [collapsed, setCollapsed] = useState<Set<string>>(new Set())
  const headingId = useId()
  const panelRef = useRef<HTMLDivElement>(null)
  useEffect(() => onSettings(setSettings), [])
  useEscapeToClose(() => runtime.close(), runtime.open)
  // Focus moves into the panel when it opens, so keyboard users land on the results.
  useEffect(() => {
    if (!runtime.open) return
    const timer = setTimeout(() => {
      const panel = panelRef.current
      ;(panel?.querySelector<HTMLElement>('.a11y-issue__main') ?? panel?.querySelector<HTMLElement>('.ck-close'))?.focus()
    }, 30)
    return () => clearTimeout(timer)
  }, [runtime.open])
  // Univer's own side panel opens in the same place: give way to it rather than cover it.
  useEffect(() => {
    if (!runtime.open) return
    const timer = setInterval(() => {
      const sidebar = document.querySelector<HTMLElement>('section[data-u-comp=sidebar][aria-expanded=true]')
      if (sidebar && sidebar.getBoundingClientRect().width > 0) runtime.close(false)
    }, 300)
    return () => clearInterval(timer)
  }, [runtime, runtime.open])
  // A fix removes the row that had focus: keep focus in the panel, on the next issue (or the close button).
  useEffect(() => {
    if (!runtime.open || (document.activeElement && document.activeElement !== document.body)) return
    const panel = panelRef.current
    ;(panel?.querySelector<HTMLElement>('.a11y-issue__main') ?? panel?.querySelector<HTMLElement>('.ck-close'))?.focus()
  })
  if (!runtime.open) return null
  const result = runtime.result()
  const issues = result?.issues ?? []
  const toggleGroup = (key: string) => setCollapsed((current) => {
    const next = new Set(current)
    if (next.has(key)) next.delete(key)
    else next.add(key)
    return next
  })
  const toggleIssue = (id: string) => {
    runtime.expanded = runtime.expanded === id ? null : id
    setCollapsed((c) => new Set(c))
  }
  return (
    <div ref={panelRef} className="ck-panel a11y-panel" role="complementary" aria-labelledby={headingId}>
      <div className="ck-head">
        <h2 id={headingId} className="a11y-title">Accessibility</h2>
        <button type="button" className="ck-close" onClick={() => runtime.close()} aria-label="Close Accessibility panel">×</button>
      </div>
      <div className="ck-counts" aria-live="polite">
        <span className="ck-fail">{result?.errors ?? 0} error{result?.errors === 1 ? '' : 's'}</span>
        <span className="ck-warn">{result?.warnings ?? 0} warning{result?.warnings === 1 ? '' : 's'}</span>
        <span className="ck-muted">{result?.tips ?? 0} tip{result?.tips === 1 ? '' : 's'}</span>
        {result?.truncated ? <span className="ck-muted">large sheets checked in part</span> : null}
      </div>
      <div className="ck-list">
        {!issues.length ? <p className="a11y-empty">No accessibility issues found. People with disabilities should not have difficulty reading or navigating this workbook.</p> : null}
        {SEVERITY_ORDER.map((severity) => {
          const list = issues.filter((i) => i.severity === severity)
          if (!list.length) return null
          const rules = [...new Set(list.map((i) => i.rule))]
          const key = severity
          const open = !collapsed.has(key)
          return (
            <section key={severity} className="a11y-group" aria-label={SEVERITY_LABEL[severity]}>
              <h3>
                <button type="button" className="a11y-group__toggle" aria-expanded={open} onClick={() => toggleGroup(key)}>
                  <span className={SEVERITY_TONE[severity]}>{SEVERITY_LABEL[severity]}</span> ({list.length})
                </button>
              </h3>
              {open ? rules.map((rule: RuleId) => {
                const items = list.filter((i) => i.rule === rule)
                const ruleKey = `${severity}:${rule}`
                const ruleOpen = !collapsed.has(ruleKey)
                return (
                  <div key={rule} className="a11y-rule">
                    <h4>
                      <button type="button" className="a11y-group__toggle" aria-expanded={ruleOpen} onClick={() => toggleGroup(ruleKey)}>
                        {RULES[rule].title} ({items.length})
                      </button>
                    </h4>
                    {ruleOpen ? (
                      <ul>
                        {items.map((issue) => <IssueRow key={issue.id} runtime={runtime} issue={issue} open={runtime.expanded === issue.id} toggle={() => toggleIssue(issue.id)} />)}
                      </ul>
                    ) : null}
                  </div>
                )
              }) : null}
            </section>
          )
        })}
      </div>
      <div className="ck-foot a11y-foot">
        <label><input type="checkbox" checked={settings.announceCells} onChange={(event) => writeSettings({ announceCells: event.target.checked })} /> Announce the active cell to screen readers</label>
        <label><input type="checkbox" checked={settings.statusBar} onChange={(event) => writeSettings({ statusBar: event.target.checked })} /> Keep checking while I work (status bar)</label>
      </div>
    </div>
  )
}
