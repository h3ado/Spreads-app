/**
 * The Model Check panel's integrity sections: one section per rule with findings (cell
 * link, severity, why, Fix, Ignore), a summary line, and the per-workbook rule settings
 * (on/off and severity, saved in SHEET_INTEGRITY_PLUGIN).
 */
import { describeFix } from '../fixes'
import { ruleSetting } from '../engine'
import { INTEGRITY_RULE_INFO, INTEGRITY_RULES, INTEGRITY_SEVERITIES, type IntegrityFinding, type IntegrityRuleId, type IntegritySettings, type IntegritySeverity } from '../types'
import type { IntegrityStatusState } from '../status'

/** Rows drawn per rule at most; counts stay complete. */
const MAX_ROWS = 200

export interface IntegrityFindingView extends IntegrityFinding {
  label: string
  ignored: boolean
}

export interface IntegritySectionProps {
  state: IntegrityStatusState
  findings: IntegrityFindingView[]
  settings: IntegritySettings
  showIgnored: boolean
  select(finding: IntegrityFinding): void
  fix(finding: IntegrityFinding): void
  ignore(finding: IntegrityFinding, ignore: boolean): void
  setRule(rule: IntegrityRuleId, change: { enabled?: boolean; severity?: IntegritySeverity }): void
}

const RANK: Record<IntegritySeverity, number> = { error: 0, warning: 1, info: 2 }

/** Rules with findings, the most severe section first (then the rules' own order). */
function sectionOrder(findings: IntegrityFindingView[]): IntegrityRuleId[] {
  const worst = new Map<IntegrityRuleId, number>()
  for (const f of findings) worst.set(f.rule, Math.min(worst.get(f.rule) ?? 9, f.ignored ? 3 : RANK[f.severity]))
  return INTEGRITY_RULES.filter((rule) => worst.has(rule)).sort((a, b) => worst.get(a)! - worst.get(b)! || INTEGRITY_RULES.indexOf(a) - INTEGRITY_RULES.indexOf(b))
}

export function IntegritySection(props: IntegritySectionProps) {
  const { state, settings } = props
  const visible = props.findings.filter((f) => props.showIgnored || !f.ignored)
  const counts = { error: 0, warning: 0, info: 0 }
  for (const f of visible) if (!f.ignored) counts[f.severity]++
  const result = state.result

  return (
    <section className="fin-int" aria-labelledby="fin-int-title">
      <h3 id="fin-int-title" className="fin-int__title">Model integrity</h3>
      {state.error && <div className="fin-panel__error" role="alert">{state.error}</div>}
      <div className="fin-panel__summary" role="status" aria-live="polite">
        {result ? (
          <>
            <span className="fin-sev fin-sev--error">{counts.error} error{counts.error === 1 ? '' : 's'}</span>
            <span className="fin-sev fin-sev--warning">{counts.warning} warning{counts.warning === 1 ? '' : 's'}</span>
            <span className="fin-sev fin-sev--info">{counts.info} info</span>
            <span className="fin-panel__meta">
              {result.formulas.toLocaleString()} formulas in {Math.max(1, Math.round(result.ms))} ms{state.running ? ' · checking…' : ''}
              {result.truncated ? ' · stopped at 50,000 formulas: part of the workbook was not checked' : ''}
            </span>
          </>
        ) : <span className="fin-panel__meta">{state.running ? 'Checking…' : 'Not checked yet.'}</span>}
      </div>
      {result && !visible.length && <div className="fin-panel__empty">Units, signs, totals, forecasts, circularity and periods look consistent.</div>}
      {sectionOrder(visible).map((rule) => {
        const list = visible.filter((f) => f.rule === rule)
        if (!list.length) return null
        const info = INTEGRITY_RULE_INFO[rule]
        const headingId = `fin-int-${rule}`
        return (
          <section key={rule} className="fin-int__rule" aria-labelledby={headingId} data-rule={rule}>
            <h4 id={headingId} className="fin-int__heading">{info.label} <span className="fin-panel__meta">({list.length})</span></h4>
            <ul className="fin-int__list" aria-labelledby={headingId}>
              {list.slice(0, MAX_ROWS).map((finding) => (
                <li key={finding.id} className={`fin-int__item${finding.ignored ? ' fin-finding--ignored' : ''}`} data-finding={finding.id}>
                  <div className="fin-int__head">
                    <span className={`fin-sev fin-sev--${finding.severity}`}>{finding.severity}</span>
                    <button type="button" className="fin-int__cell" onClick={() => props.select(finding)} aria-label={`Go to ${finding.label}`}>{finding.label}</button>
                    <span className="fin-int__actions">
                      {finding.fix && !finding.ignored && (
                        <button type="button" className="fin-int__fix" title={`${finding.fix.label}. ${describeFix(finding.fix)}`} onClick={() => props.fix(finding)}>Fix</button>
                      )}
                      <button type="button" className="fin-finding__ignore" onClick={() => props.ignore(finding, !finding.ignored)} aria-label={`${finding.ignored ? 'Restore' : 'Ignore'} ${finding.label}`}>
                        {finding.ignored ? 'Restore' : 'Ignore'}
                      </button>
                    </span>
                  </div>
                  <div className="fin-int__message">{finding.message}</div>
                  {finding.fix && !finding.ignored && <div className="fin-panel__meta fin-int__fixtext">Fix: {finding.fix.label}</div>}
                </li>
              ))}
            </ul>
            {list.length > MAX_ROWS && <div className="fin-panel__meta">Showing the first {MAX_ROWS} of {list.length.toLocaleString()}.</div>}
          </section>
        )
      })}
      <details className="fin-panel__options">
        <summary>Integrity rules for this workbook</summary>
        <table className="fin-int__settings">
          <thead><tr><th scope="col">Rule</th><th scope="col">On</th><th scope="col">Severity</th></tr></thead>
          <tbody>
            {sectionOrder(visible).map((rule) => {
              const setting = ruleSetting(settings, rule)
              const info = INTEGRITY_RULE_INFO[rule]
              return (
                <tr key={rule} title={info.description}>
                  <th scope="row">{info.label}</th>
                  <td><input type="checkbox" checked={setting.enabled} aria-label={`Check ${info.label}`} onChange={(event) => props.setRule(rule, { enabled: event.target.checked })} /></td>
                  <td>
                    <select value={setting.severity} aria-label={`Severity of ${info.label}`} onChange={(event) => props.setRule(rule, { severity: event.target.value as IntegritySeverity })}>
                      {INTEGRITY_SEVERITIES.map((s) => <option key={s} value={s}>{s}</option>)}
                    </select>
                  </td>
                </tr>
              )
            })}
          </tbody>
        </table>
      </details>
    </section>
  )
}
