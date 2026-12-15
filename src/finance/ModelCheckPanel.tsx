/**
 * The Model Check side panel: findings by severity, click to select the cell,
 * Ignore (saved with the workbook), rule switches and the hard-coded allow-list.
 */
import { useState, useSyncExternalStore } from 'react'
import { MODEL_RULE_INFO, MODEL_RULES } from '../audit/model-check'
import type { FinanceController, FindingView } from './runtime'
import { IntegritySection } from './integrity/ui/IntegritySection'

/** Rows drawn at most; the summary still counts everything. */
const MAX_ROWS = 500
const ORDER = { high: 0, medium: 1, low: 2 } as const

export function ModelCheckPanel({ controller }: { controller: FinanceController }) {
  useSyncExternalStore(controller.subscribe, controller.getVersion)
  const view = controller.view
  const [allowText, setAllowText] = useState<string | null>(null)
  const visible = view.findings.filter((finding) => view.showIgnored || !finding.ignored)
  const sorted = [...visible].sort((a, b) => ORDER[a.severity] - ORDER[b.severity])
  const counts = { high: 0, medium: 0, low: 0 }
  for (const finding of visible) counts[finding.severity]++
  const ignoredCount = view.findings.filter((finding) => finding.ignored).length + view.integrityFindings.filter((finding) => finding.ignored).length

  const saveAllow = () => {
    if (allowText === null) return
    const numbers = allowText.split(/[\s,;]+/).filter(Boolean).map(Number)
    if (numbers.some((n) => !Number.isFinite(n))) return
    controller.setAllowList(numbers)
    setAllowText(null)
  }

  const row = (finding: FindingView) => (
    <li key={finding.id} className={`fin-finding fin-finding--${finding.severity}${finding.ignored ? ' fin-finding--ignored' : ''}`}>
      <button type="button" className="fin-finding__main" onClick={() => controller.select(finding)} title={finding.formula ?? undefined}>
        <span className={`fin-badge fin-badge--${finding.severity}`}>{finding.severity}</span>
        <span className="fin-finding__cell">{finding.label}</span>
        <span className="fin-finding__rule">{MODEL_RULE_INFO[finding.rule].label}</span>
        <span className="fin-finding__reason">{finding.reason}</span>
      </button>
      <button type="button" className="fin-finding__ignore" onClick={() => controller.setIgnored([finding.id], !finding.ignored)}>
        {finding.ignored ? 'Restore' : 'Ignore'}
      </button>
    </li>
  )

  return (
    <div className="fin-panel" onKeyDown={(event) => event.stopPropagation()}>
      <div className="fin-panel__bar">
        <button type="button" onClick={() => void controller.runModelCheck()} disabled={view.running}>{view.running ? 'Checking…' : 'Check Again'}</button>
        <select value={view.scope} aria-label="What to check" onChange={(event) => controller.setScope(event.target.value as 'workbook' | 'sheet')}>
          <option value="workbook">Whole workbook</option>
          <option value="sheet">This sheet</option>
        </select>
        <label className="fin-panel__toggle">
          <input type="checkbox" checked={view.showIgnored} onChange={(event) => controller.setShowIgnored(event.target.checked)} />
          Show ignored ({ignoredCount})
        </label>
      </div>
      {view.error && <div className="fin-panel__error" role="alert">{view.error}</div>}
      {view.result && (
        <div className="fin-panel__summary" role="status">
          <span className="fin-badge fin-badge--high">{counts.high} high</span>
          <span className="fin-badge fin-badge--medium">{counts.medium} medium</span>
          <span className="fin-badge fin-badge--low">{counts.low} low</span>
          <span className="fin-panel__meta">{view.result.formulas.toLocaleString()} formulas in {Math.max(1, Math.round(view.result.ms))} ms{view.result.truncated ? ' (stopped at the first 20,000 findings)' : ''}</span>
        </div>
      )}
      {view.result && !sorted.length && <div className="fin-panel__empty">No findings. {ignoredCount ? `${ignoredCount} ignored.` : ''}</div>}
      <ul className="fin-findings" aria-label="Findings">
        {sorted.slice(0, MAX_ROWS).map(row)}
      </ul>
      {sorted.length > MAX_ROWS && <div className="fin-panel__meta">Showing the first {MAX_ROWS} of {sorted.length.toLocaleString()}.</div>}
      {view.integrity && (
        <IntegritySection
          state={view.integrity}
          findings={view.integrityFindings}
          settings={view.integritySettings}
          showIgnored={view.showIgnored}
          select={(finding) => controller.select(finding)}
          fix={(finding) => void controller.guard(() => controller.applyIntegrityFix(finding))}
          ignore={(finding, ignore) => controller.setIntegrityIgnored(finding, ignore)}
          setRule={(rule, change) => controller.setIntegrityRule(rule, change)}
        />
      )}
      <details className="fin-panel__options">
        <summary>Formula rules and allowed numbers</summary>
        <div className="fin-panel__rules">
          {MODEL_RULES.map((rule) => (
            <label key={rule}>
              <input type="checkbox" checked={view.rules[rule]} onChange={(event) => controller.setRule(rule, event.target.checked)} />
              {MODEL_RULE_INFO[rule].label}
            </label>
          ))}
        </div>
        <label className="fin-panel__allow">
          Numbers allowed in formulas (not reported as hard-coded):
          <input
            type="text"
            value={allowText ?? view.allow.join(', ')}
            onChange={(event) => setAllowText(event.target.value)}
            onBlur={saveAllow}
            onKeyDown={(event) => {
              if (event.key === 'Enter') saveAllow()
            }}
          />
        </label>
        <button type="button" onClick={() => controller.setAllowList(null)}>Restore default list</button>
      </details>
    </div>
  )
}
