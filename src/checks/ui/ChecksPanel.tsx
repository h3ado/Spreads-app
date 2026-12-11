/**
 * The Spreadsheet Tests panel: pass/fail counts, each rule with its result
 * (click to go to the failing cells), Run all, and a form to add or edit a rule.
 */
import { useState, useSyncExternalStore } from 'react'
import { CHECK_KINDS, type CheckKind, type CheckResult, type CheckRule, type Severity } from '../model'
import type { ChecksPanelController } from '../panel'

const ICON: Record<CheckResult['status'], string> = { pass: '✓', fail: '✗', invalid: '?', off: '–' }

type Draft = Omit<CheckRule, 'id' | 'sheetId'> & { id?: string; sheetId?: string }

const blankDraft = (range: string): Draft => ({ name: '', kind: 'notBlank', severity: 'error', range })

function numberOrUndefined(text: string): number | undefined {
  if (text.trim() === '') return undefined
  const n = Number(text)
  return Number.isFinite(n) ? n : undefined
}

function RuleForm({ controller, draft, onDone }: { controller: ChecksPanelController; draft: Draft; onDone: () => void }) {
  const [rule, setRule] = useState<Draft>(draft)
  const set = (patch: Partial<Draft>) => setRule((current) => ({ ...current, ...patch }))
  const field = (label: string, input: React.ReactNode) => (
    <>
      <label>{label}</label>
      {input}
    </>
  )
  const text = (key: 'range' | 'other' | 'formula' | 'message' | 'name', placeholder = '') => (
    <input value={rule[key] ?? ''} placeholder={placeholder} onChange={(event) => set({ [key]: event.target.value })} aria-label={key} />
  )
  const num = (key: 'expected' | 'tolerance' | 'min' | 'max') => (
    <input value={rule[key] ?? ''} inputMode="decimal" onChange={(event) => set({ [key]: numberOrUndefined(event.target.value) })} aria-label={key} />
  )
  const kind = rule.kind
  return (
    <div className="ck-form">
      {field('Name', text('name', CHECK_KINDS.find((k) => k.kind === kind)?.label))}
      {field('Test', (
        <select value={kind} onChange={(event) => set({ kind: event.target.value as CheckKind })} aria-label="Test">
          {CHECK_KINDS.map((k) => <option key={k.kind} value={k.kind}>{k.label}</option>)}
        </select>
      ))}
      {kind === 'formula' ? field('Formula', text('formula', '=B10=SUM(B2:B9)')) : null}
      {field(kind === 'formula' ? 'Cells to mark' : kind === 'equals' ? 'A' : 'Range', text('range', 'B2:B10'))}
      {kind === 'equals' ? field('B (range or cell)', text('other', 'C2:C10')) : null}
      {kind === 'equals' ? field('or B = number', num('expected')) : null}
      {kind === 'sum' ? field('Total in cell', text('other', 'B11')) : null}
      {kind === 'sum' ? field('or total =', num('expected')) : null}
      {kind === 'equals' || kind === 'sum' ? field('Tolerance', num('tolerance')) : null}
      {kind === 'between' ? field('Minimum', num('min')) : null}
      {kind === 'between' ? field('Maximum', num('max')) : null}
      {field('Severity', (
        <select value={rule.severity} onChange={(event) => set({ severity: event.target.value as Severity })} aria-label="Severity">
          <option value="error">Error</option>
          <option value="warning">Warning</option>
        </select>
      ))}
      {field('Message', text('message', 'Shown when it fails (optional)'))}
      <div className="ck-form__buttons">
        <button type="button" onClick={onDone}>Cancel</button>
        <button type="button" className="ck-primary" onClick={() => { controller.save(rule); onDone() }}>{rule.id ? 'Save' : 'Add test'}</button>
      </div>
    </div>
  )
}

export function ChecksPanel({ controller }: { controller: ChecksPanelController }) {
  useSyncExternalStore(controller.subscribe, controller.getVersion)
  const [draft, setDraft] = useState<Draft | null>(null)
  if (!controller.open) return null
  const summary = controller.results()
  const rules = controller.rules()
  const byId = new Map(summary.results.map((r) => [r.id, r]))
  return (
    <div className="ck-panel" role="complementary" aria-label="Spreadsheet Tests">
      <div className="ck-head">
        <span>Spreadsheet Tests</span>
        <button type="button" className="ck-close" onClick={() => controller.close()} aria-label="Close">×</button>
      </div>
      <div className="ck-counts">
        <span className="ck-pass">{summary.passed} passed</span>
        <span className="ck-fail">{summary.errors} failed</span>
        <span className="ck-warn">{summary.warnings} warning{summary.warnings === 1 ? '' : 's'}</span>
        {summary.invalid ? <span className="ck-muted">{summary.invalid} need fixing</span> : null}
        <span className="ck-muted">{summary.at ? `${Math.round(summary.elapsedMs)} ms` : ''}</span>
      </div>
      <div className="ck-list">
        {rules.length ? rules.map((rule) => {
          const result = byId.get(rule.id)
          const status = result?.status ?? 'off'
          const tone = status === 'pass' ? 'ck-pass' : status === 'fail' ? (rule.severity === 'error' ? 'ck-fail' : 'ck-warn') : 'ck-muted'
          return (
            <div key={rule.id} className="ck-item" onClick={() => result && controller.reveal(result)} title={result?.cells.length ? 'Go to the failing cells' : ''}>
              <span className={tone}>{ICON[status]}</span>
              <span>{rule.name}</span>
              <span className="ck-item__actions" onClick={(event) => event.stopPropagation()}>
                <button type="button" onClick={() => setDraft(rule)} aria-label={`Edit ${rule.name}`}>Edit</button>
                <button type="button" onClick={() => controller.remove(rule.id)} aria-label={`Delete ${rule.name}`}>×</button>
              </span>
              {result && status !== 'pass' ? <span className="ck-item__detail">{result.detail}</span> : null}
            </div>
          )
        }) : <div className="ck-item__detail" style={{ padding: '8px 14px' }}>No tests yet. Add one to check totals, ranges, blanks, duplicates or any formula every time the workbook recalculates.</div>}
      </div>
      {draft ? <RuleForm key={draft.id ?? 'new'} controller={controller} draft={draft} onDone={() => setDraft(null)} /> : null}
      <div className="ck-foot">
        <button type="button" className="ck-primary" onClick={() => setDraft(blankDraft(controller.selectionText()))}>Add test</button>
        <button type="button" onClick={() => void controller.runAll()}>Run all</button>
      </div>
    </div>
  )
}
