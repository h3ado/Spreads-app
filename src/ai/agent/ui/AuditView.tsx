/**
 * "Audit this model" in the assistant panel: the checks that ran, Claude's conversation
 * (its explanation, with cell links, and each fix as a proposal card), budget pauses,
 * and the final report (counts by severity, grouped findings with cell links, export
 * to a notebook page). Text from the workbook and from Claude is always rendered as
 * text (src/ai/markdown.ts via the panel's Markdown), never as HTML.
 */
import { type ReactNode, useRef, useSyncExternalStore } from 'react'
import { icon } from '../../../icons'
import type { Item } from '../../loop'
import type { AssistantController } from '../../runtime'
import { type ChipTone, Glyph, Spinner, StatusChip, turnStarts, usePinToEnd } from '../../ui/controls'
import { controllerLinks, LinkedText, RefButton } from '../../ui/links'
import { formatUsage } from '../../usage'
import type { AuditSeverity } from '../../review/audit-tools'
import { type AuditPhase, type AuditState, SOURCE_LABELS } from '../audit'
import { formatBudget, raiseLabel } from '../budget'
import './task.css'

type RenderItem = (item: Item, first: boolean) => ReactNode

const SEVERITY_LABEL: Record<AuditSeverity, string> = { high: 'High', medium: 'Medium', low: 'Low' }

/** A severity in words, with a mark: an exclamation mark for high and medium, a dash for low. */
function Severity({ severity, children }: { severity: AuditSeverity; children: ReactNode }) {
  return (
    <span className={`ai-chip ai-audit-sev ai-audit-sev--${severity}`}>
      <span className="ai-chip__mark" aria-hidden="true">{severity === 'low' ? <span className="ai-chip__dash" /> : <Glyph name="alert" size={10} />}</span>
      {children}
    </span>
  )
}

function Counts({ counts, label }: { counts: Record<AuditSeverity, number>; label: string }) {
  return (
    <div className="ai-audit-counts" role="group" aria-label={label}>
      {(['high', 'medium', 'low'] as const).map((s) => <Severity key={s} severity={s}>{SEVERITY_LABEL[s]}: {counts[s]}</Severity>)}
    </div>
  )
}

function Report({ controller, state }: { controller: AssistantController; state: AuditState }) {
  const report = state.report!
  const links = controllerLinks(controller)
  return (
    <div className="ai-task-report ai-audit-report" role="group" aria-label="Audit report">
      <div className="ai-task-report__title">{icon('ai-audit-model-icon', 16)}Audit report</div>
      <div className="ai-audit-summary"><LinkedText text={report.summary} links={links} /></div>
      <Counts counts={report.grouped} label="Findings by severity" />
      <div className="ai-hint">
        The checks found {report.checks.high + report.checks.medium + report.checks.low} items ({report.checks.high} high, {report.checks.medium} medium, {report.checks.low} low)
        {report.bySource.length ? `: ${report.bySource.map((s) => `${SOURCE_LABELS[s.source]} ${s.total}`).join(', ')}` : ''}.
      </div>
      {report.findings.length > 0 && (
        <ol className="ai-audit-findings" aria-label="Findings">
          {report.findings.map((finding, i) => (
            <li key={i}>
              <div className="ai-audit-finding__head">
                <Severity severity={finding.severity}>{SEVERITY_LABEL[finding.severity]}</Severity>
                <span className="ai-audit-finding__title">{finding.title}</span>
              </div>
              {finding.explanation && <div><LinkedText text={finding.explanation} links={links} /></div>}
              {finding.cells.length > 0 && (
                <div className="ai-audit-finding__cells">
                  {finding.cells.map((cell, j) => {
                    const target = links.index.resolve(cell)
                    return target ? <RefButton key={j} text={cell} target={target} links={links} /> : <span key={j}>{cell}</span>
                  })}
                </div>
              )}
              {finding.fix && <div className="ai-hint">Fix: {finding.fix}</div>}
            </li>
          ))}
        </ol>
      )}
      {report.fixes.length > 0 && <div className="ai-hint">{report.fixes.length} fix{report.fixes.length === 1 ? '' : 'es'} applied, each one undo step (named "AI audit fix …" in Undo History).</div>}
      <div className="ai-proposal__buttons">
        <button type="button" className="ai-iconed" onClick={() => controller.exportAuditToNotebook()}>{icon('notebook-icon', 16)}Export to notebook</button>
      </div>
    </div>
  )
}

/** The panel's body while an audit is active. */
const PHASE_LABEL: Record<AuditPhase, string> = { idle: 'Idle', running: 'Running', paused: 'Paused', done: 'Done', stopped: 'Stopped', failed: 'Failed' }
const PHASE_TONE: Record<AuditPhase, ChipTone> = { idle: 'quiet', running: 'run', paused: 'wait', done: 'ok', stopped: 'quiet', failed: 'bad' }

export function AuditView({ controller, renderItem, actions = null }: { controller: AssistantController; renderItem: RenderItem; actions?: ReactNode }) {
  const audit = controller.audit
  const state = useSyncExternalStore(audit.subscribe, audit.getState)
  const session = state.session
  const sessionState = useSyncExternalStore(session?.subscribe ?? (() => () => {}), session?.getState ?? (() => null))
  const listRef = useRef<HTMLDivElement>(null)
  const busy = audit.busy
  const items = sessionState?.items ?? []
  const waiting = items.filter((i) => i.kind === 'proposal' && i.proposal.status === 'pending').map((i) => i.id).join()
  usePinToEnd(listRef, [state, sessionState], `${state.phase}|${waiting}|${!!state.report}`)
  const starts = turnStarts(items)
  return (
    <div className="ai-task ai-audit" ref={listRef}>
      <div className="ai-mode">
        <span className="ai-mode__name">{icon('ai-audit-model-icon', 16)}<strong>Model audit</strong></span>
        <StatusChip tone={PHASE_TONE[state.phase]}>{PHASE_LABEL[state.phase]}</StatusChip>
      </div>
      <div className="ai-task-budget"><span>{formatBudget(state.limits, state.used).replace('Steps', 'Fixes')}</span></div>
      {state.checks.length > 0 && (
        <ul className="ai-audit-checks" role="list" aria-label="Checks run">
          {state.checks.map((check) => (
            <li key={check.source}>{SOURCE_LABELS[check.source]}: {check.findings.length} finding{check.findings.length === 1 ? '' : 's'}</li>
          ))}
        </ul>
      )}
      <div className="ai-audit-log">{items.map((item) => <div key={item.id}>{renderItem(item, starts.has(item.id))}</div>)}</div>
      {busy && !state.pause && !items.some((i) => i.kind === 'proposal' && i.proposal.status === 'pending') && <div className="ai-working"><Spinner />Working…</div>}
      {state.pause && (
        <div className="ai-task-pause" role="alert">
          <div className="ai-task-pause__title">Paused: a limit is reached</div>
          <div>{state.pause.message}</div>
          <div className="ai-proposal__buttons">
            <button type="button" className="ai-primary" onClick={() => audit.answer(true)}>{raiseLabel(state.pause.kind, state.limits)}</button>
            <button type="button" onClick={() => controller.stopAudit()}>Stop the audit</button>
          </div>
        </div>
      )}
      {state.notice && <div className={`ai-notice ai-notice--${state.notice.tone}`}>{state.notice.text}</div>}
      {state.report && <Report controller={controller} state={state} />}
      <div className="ai-task-footer">
        {busy && <button type="button" className="ai-stop" onClick={() => controller.stopAudit()}><Glyph name="stop" />Stop</button>}
        {!busy && <button type="button" onClick={() => controller.startAudit()}>Audit again</button>}
        {!busy && <button type="button" onClick={() => controller.endAudit()}>End audit</button>}
        {actions}
        <span className="ai-usage" title="The audit's conversation, priced at list rates">{formatUsage(audit.usage())}</span>
      </div>
    </div>
  )
}
