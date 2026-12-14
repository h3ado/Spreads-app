/**
 * The Alerts dialog (Data › Automate › Alerts…, lazy chunk): rules (create, edit, turn off,
 * delete), the log of alerts fired this session, and the "Notify me on this computer" switch.
 * Everything from the workbook is rendered as text.
 */
import type { FUniver } from '@univerjs/presets'
import { useEffect, useState, useSyncExternalStore } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { useEscapeToClose } from '../../app/use-escape'
import { describeCondition, MAX_COOLDOWN_MINUTES, MAX_MESSAGE, MAX_NAME, type AlertCondition, type AlertRule, type AlertTarget } from '../model'
import { notifyPreference, permissionState, requestPermission, setNotifyPreference, type PermissionState } from '../notify'
import type { AlertsService } from '../service'
import type { AlertsTab } from '../status'
import { cellAddress, parseTargetText } from '../target'
import '../../schedule/ui/automate.css'

export class AlertsDialogHost {
  private root: Root | null = null
  private element: HTMLElement | null = null
  private open = false
  tab: AlertsTab = 'rules'
  private version = 0
  private readonly listeners = new Set<() => void>()
  private returnFocus: HTMLElement | null = null

  constructor(readonly api: FUniver, readonly service: AlertsService) {}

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

  show(tab: AlertsTab = 'rules'): void {
    if (!this.root) {
      this.element = document.createElement('div')
      document.body.appendChild(this.element)
      this.root = createRoot(this.element)
      this.root.render(<Host host={this} />)
    }
    if (!this.open) this.returnFocus = document.activeElement instanceof HTMLElement ? document.activeElement : null
    this.open = true
    this.setTab(tab)
  }

  setTab(tab: AlertsTab): void {
    this.tab = tab
    this.service.watchingLog = this.open && tab === 'log'
    if (this.service.watchingLog) this.service.markSeen()
    this.changed()
  }

  close(): void {
    this.open = false
    this.service.watchingLog = false
    this.changed()
    this.returnFocus?.focus?.()
    this.returnFocus = null
  }

  dispose(): void {
    this.service.watchingLog = false
    const root = this.root
    this.root = null
    if (root) queueMicrotask(() => root.unmount())
    this.element?.remove()
  }
}

function Host({ host }: { host: AlertsDialogHost }) {
  useSyncExternalStore(host.subscribe, host.getVersion)
  return host.isOpen() ? <AlertsDialog host={host} /> : null
}

type TargetKind = 'cell' | 'check'
type ConditionKind = AlertCondition['kind'] | 'becomes-true' | 'becomes-false'

interface Draft {
  id?: string
  name: string
  targetKind: TargetKind
  targetText: string
  checkId: string
  condition: Exclude<ConditionKind, 'becomes'>
  threshold: string
  message: string
  cooldown: string
}

const emptyDraft = (): Draft => ({ name: '', targetKind: 'cell', targetText: '', checkId: '', condition: 'above', threshold: '100', message: '', cooldown: '0' })

function conditionOf(draft: Draft): AlertCondition | string {
  switch (draft.condition) {
    case 'becomes-true': return { kind: 'becomes', value: true }
    case 'becomes-false': return { kind: 'becomes', value: false }
    case 'above':
    case 'below': {
      const threshold = Number(draft.threshold.trim())
      if (!draft.threshold.trim() || !Number.isFinite(threshold)) return 'Enter a number to compare with.'
      return { kind: draft.condition, threshold }
    }
    default: return { kind: draft.condition }
  }
}

function conditionKind(condition: AlertCondition): Draft['condition'] {
  if (condition.kind === 'becomes') return condition.value ? 'becomes-true' : 'becomes-false'
  return condition.kind
}

function AlertsDialog({ host }: { host: AlertsDialogHost }) {
  const { service, api } = host
  useSyncExternalStore(service.subscribe, service.getVersion)
  useEscapeToClose(() => host.close())
  const rules = service.rules()
  const checks = service.checks()
  const [draft, setDraft] = useState<Draft>(emptyDraft)
  const [message, setMessage] = useState<{ text: string; tone: 'info' | 'error' } | null>(null)
  const [permission, setPermission] = useState<PermissionState>(permissionState)
  const [notifyOn, setNotifyOn] = useState(notifyPreference)
  useEffect(() => {
    if (host.tab === 'log') service.markSeen()
  })

  const sheetName = (sheetId: string) => api.getActiveWorkbook()?.getSheetBySheetId(sheetId)?.getSheetName() ?? null
  const targetText = (target: AlertTarget): string => {
    if (target.kind === 'cell') return target.lost ? '#REF!' : cellAddress(sheetName(target.sheetId), target.row, target.column)
    if (target.kind === 'name') return target.name
    return `Test: ${checks.find((c) => c.id === target.checkId)?.name ?? '(deleted test)'}`
  }

  const useSelection = () => {
    const sheet = api.getActiveWorkbook()?.getActiveSheet()
    const range = sheet?.getSelection()?.getActiveRange()
    if (!sheet || !range) return
    setDraft({ ...draft, targetKind: 'cell', targetText: cellAddress(sheet.getSheetName(), range.getRow(), range.getColumn()) })
  }

  const resolveTarget = (): AlertTarget | string => {
    if (draft.targetKind === 'check') return draft.checkId ? { kind: 'check', checkId: draft.checkId } : 'Choose a spreadsheet test.'
    const parsed = parseTargetText(draft.targetText)
    if (!parsed) return 'Enter a cell such as A1 or Sheet1!B5, or a defined name.'
    const workbook = api.getActiveWorkbook()
    if (parsed.kind === 'name') return workbook?.getDefinedName(parsed.name) ? { kind: 'name', name: parsed.name } : `There is no defined name "${parsed.name}" in this workbook.`
    const sheet = parsed.sheet ? workbook?.getSheetByName(parsed.sheet) : workbook?.getActiveSheet()
    if (!sheet) return `There is no sheet "${parsed.sheet}".`
    return { kind: 'cell', sheetId: sheet.getSheetId(), row: parsed.row, column: parsed.column }
  }

  const save = () => {
    const target = resolveTarget()
    if (typeof target === 'string') return setMessage({ text: target, tone: 'error' })
    const condition = conditionOf(draft)
    if (typeof condition === 'string') return setMessage({ text: condition, tone: 'error' })
    const cooldown = draft.cooldown.trim() ? Number(draft.cooldown) : 0
    if (!Number.isFinite(cooldown) || cooldown < 0 || cooldown > MAX_COOLDOWN_MINUTES) return setMessage({ text: `Cooldown is a number of minutes from 0 to ${MAX_COOLDOWN_MINUTES}.`, tone: 'error' })
    const name = draft.name.trim() || `${targetText(target)} ${describeCondition(condition)}`
    const rule: Omit<AlertRule, 'id'> & { id?: string } = { id: draft.id, name, target, condition }
    if (draft.message.trim()) rule.message = draft.message
    if (cooldown > 0) rule.cooldownMinutes = cooldown
    const existing = draft.id ? rules.find((r) => r.id === draft.id) : null
    if (existing?.enabled === false) rule.enabled = false
    const problem = service.save(rule)
    if (problem) return setMessage({ text: problem, tone: 'error' })
    setMessage({ text: `${draft.id ? 'Saved' : 'Added'} the alert "${name.slice(0, MAX_NAME)}".`, tone: 'info' })
    setDraft(emptyDraft())
  }

  const edit = (rule: AlertRule) => {
    setMessage(null)
    setDraft({
      id: rule.id,
      name: rule.name,
      targetKind: rule.target.kind === 'check' ? 'check' : 'cell',
      targetText: rule.target.kind === 'check' ? '' : targetText(rule.target),
      checkId: rule.target.kind === 'check' ? rule.target.checkId : '',
      condition: conditionKind(rule.condition),
      threshold: rule.condition.kind === 'above' || rule.condition.kind === 'below' ? String(rule.condition.threshold) : '100',
      message: rule.message ?? '',
      cooldown: String(rule.cooldownMinutes ?? 0),
    })
  }

  const turnOnNotifications = async () => {
    const state = await requestPermission()
    setPermission(state)
    if (state === 'granted') {
      setNotifyPreference(true)
      setNotifyOn(true)
      setMessage({ text: 'Alerts will also show as notifications on this computer.', tone: 'info' })
    } else if (state === 'denied') setMessage({ text: 'The browser blocked notifications for this site. Allow them in the browser’s site settings, then try again. Alerts still show inside the app.', tone: 'error' })
    else if (state === 'unsupported') setMessage({ text: 'This browser cannot show notifications. Alerts still show inside the app.', tone: 'error' })
    else setMessage({ text: 'Notifications were not allowed. Alerts still show inside the app.', tone: 'info' })
  }

  const unitId = service.activeUnitId()
  const trusted = service.notificationsTrusted(unitId)
  const entries = service.entries()
  const tab = host.tab
  const needsThreshold = draft.condition === 'above' || draft.condition === 'below'

  return (
    <div className="amt-overlay" role="presentation" onMouseDown={(event) => event.target === event.currentTarget && host.close()}>
      <div className="amt-dialog" role="dialog" aria-modal="true" aria-labelledby="amt-alerts-title">
        <div className="amt-head">
          <h2 id="amt-alerts-title">Alerts</h2>
          <div className="amt-tabs" role="tablist" aria-label="Alerts views">
            <button type="button" role="tab" id="amt-tab-rules" aria-controls="amt-panel" aria-selected={tab === 'rules'} onClick={() => host.setTab('rules')}>Rules</button>
            <button type="button" role="tab" id="amt-tab-log" aria-controls="amt-panel" aria-selected={tab === 'log'} onClick={() => host.setTab('log')}>Log{entries.length ? ` (${entries.length})` : ''}</button>
          </div>
          <button type="button" className="amt-close" aria-label="Close" onClick={() => host.close()}>×</button>
        </div>
        <div className="amt-body" id="amt-panel" role="tabpanel" aria-labelledby={tab === 'log' ? 'amt-tab-log' : 'amt-tab-rules'}>
          {tab === 'rules' ? (
            <>
              {rules.length ? (
                <table className="amt-table" aria-label="Alert rules">
                  <thead><tr><th scope="col">On</th><th scope="col">Alert</th><th scope="col">When</th><th scope="col">Cooldown</th><th scope="col">Actions</th></tr></thead>
                  <tbody>
                    {rules.map((rule) => (
                      <tr key={rule.id} data-alert={rule.id}>
                        <td><input type="checkbox" aria-label={`Alert ${rule.name} is on`} checked={rule.enabled !== false} onChange={(event) => service.setEnabled(rule.id, event.target.checked)} /></td>
                        <td>{rule.name}{rule.message ? <div className="amt-muted">{rule.message}</div> : null}</td>
                        <td>{targetText(rule.target)} {describeCondition(rule.condition)}</td>
                        <td>{rule.cooldownMinutes ? `${rule.cooldownMinutes} min` : 'None'}</td>
                        <td>
                          <div className="amt-actions">
                            <button type="button" onClick={() => edit(rule)}>Edit</button>
                            <button type="button" className="amt-danger" aria-label={`Delete the alert ${rule.name}`} onClick={() => service.remove(rule.id)}>Delete</button>
                          </div>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              ) : <p className="amt-empty amt-muted">No alerts yet. An alert fires once when its condition starts to hold, and again only after it stopped holding.</p>}
              <form className="amt-form" onSubmit={(event) => { event.preventDefault(); save() }}>
                <fieldset>
                  <legend>{draft.id ? 'Edit alert' : 'New alert'}</legend>
                  <label className="amt-field">
                    <span>Watch</span>
                    <select value={draft.targetKind} onChange={(event) => setDraft({ ...draft, targetKind: event.target.value as TargetKind, condition: event.target.value === 'check' ? 'becomes-false' : draft.condition })}>
                      <option value="cell">A cell or defined name</option>
                      <option value="check" disabled={!checks.length}>A spreadsheet test</option>
                    </select>
                  </label>
                  {draft.targetKind === 'cell' ? (
                    <>
                      <label className="amt-field">
                        <span>Cell or name</span>
                        <input type="text" value={draft.targetText} placeholder="A1, Sheet1!B5 or a name" maxLength={300} onChange={(event) => setDraft({ ...draft, targetText: event.target.value })} />
                      </label>
                      <button type="button" title="Use the selected cell" onClick={useSelection}>Use selection</button>
                    </>
                  ) : (
                    <label className="amt-field">
                      <span>Test</span>
                      <select value={draft.checkId} onChange={(event) => setDraft({ ...draft, checkId: event.target.value })}>
                        <option value="">Choose a test…</option>
                        {checks.map((check) => <option key={check.id} value={check.id}>{check.name}</option>)}
                      </select>
                    </label>
                  )}
                  <label className="amt-field">
                    <span>Condition</span>
                    <select value={draft.condition} onChange={(event) => setDraft({ ...draft, condition: event.target.value as Draft['condition'] })}>
                      <option value="above">goes above</option>
                      <option value="below">goes below</option>
                      <option value="becomes-true">becomes TRUE</option>
                      <option value="becomes-false">becomes FALSE</option>
                      <option value="changes">changes</option>
                      <option value="error">is an error</option>
                    </select>
                  </label>
                  {needsThreshold && (
                    <label className="amt-field">
                      <span>Number</span>
                      <input type="text" inputMode="decimal" value={draft.threshold} onChange={(event) => setDraft({ ...draft, threshold: event.target.value })} />
                    </label>
                  )}
                  <label className="amt-field amt-field--wide">
                    <span>Name (optional)</span>
                    <input type="text" value={draft.name} maxLength={MAX_NAME} onChange={(event) => setDraft({ ...draft, name: event.target.value })} />
                  </label>
                  <label className="amt-field amt-field--wide">
                    <span>Message (optional)</span>
                    <input type="text" value={draft.message} maxLength={MAX_MESSAGE} onChange={(event) => setDraft({ ...draft, message: event.target.value })} />
                  </label>
                  <label className="amt-field">
                    <span>Cooldown (minutes)</span>
                    <input type="number" min={0} max={MAX_COOLDOWN_MINUTES} step={1} value={draft.cooldown} onChange={(event) => setDraft({ ...draft, cooldown: event.target.value })} />
                  </label>
                  <button type="submit" className="amt-primary">{draft.id ? 'Save alert' : 'Add alert'}</button>
                  {draft.id && <button type="button" onClick={() => setDraft(emptyDraft())}>Cancel edit</button>}
                </fieldset>
              </form>
              <div className="amt-form">
                <fieldset>
                  <legend>Notifications</legend>
                  <p className="amt-field--wide">
                    {notifyOn && permission === 'granted'
                      ? 'Alerts also show as notifications on this computer (rule name, cell and value only).'
                      : permission === 'denied'
                        ? 'The browser blocks notifications for this site, so alerts show only inside the app. Allow notifications in the browser’s site settings to change that.'
                        : permission === 'unsupported'
                          ? 'This browser cannot show notifications; alerts show inside the app.'
                          : 'Alerts show inside the app. They can also show as notifications on this computer.'}
                  </p>
                  {notifyOn && permission === 'granted'
                    ? <button type="button" onClick={() => { setNotifyPreference(false); setNotifyOn(false) }}>Stop notifying me</button>
                    : permission !== 'unsupported' && permission !== 'denied' && <button type="button" onClick={() => void turnOnNotifications()}>Notify me on this computer</button>}
                  {notifyOn && permission === 'granted' && !trusted && (
                    <>
                      <p className="amt-field--wide amt-muted">This workbook was not started here, so its alerts do not show notifications until you allow it (for this session).</p>
                      <button type="button" onClick={() => service.allowNotifications()}>Allow for this workbook</button>
                    </>
                  )}
                </fieldset>
              </div>
            </>
          ) : (
            <>
              {entries.length ? (
                <table className="amt-table" aria-label="Alerts fired">
                  <thead><tr><th scope="col">Time</th><th scope="col">Alert</th><th scope="col">Target</th><th scope="col">Before</th><th scope="col">After</th><th scope="col">Notification</th></tr></thead>
                  <tbody>
                    {entries.map((entry) => (
                      <tr key={entry.id} data-alert-log={entry.ruleId}>
                        <td>{new Date(entry.at).toLocaleTimeString()}</td>
                        <td>{entry.ruleName}{entry.message ? <div className="amt-muted">{entry.message}</div> : null}</td>
                        <td>{entry.target}</td>
                        <td>{entry.before}</td>
                        <td>{entry.after}</td>
                        <td>{entry.notified === 'yes' ? 'Shown' : entry.notified === 'workbook' ? 'Off for this workbook' : entry.notified === 'blocked' ? 'Blocked' : 'Off'}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              ) : <p className="amt-empty amt-muted">No alerts have fired in this session.</p>}
              <p className="amt-muted amt-message">The log keeps the last 200 alerts of this session, on this computer only.</p>
            </>
          )}
          {message && <p className={`amt-message${message.tone === 'error' ? ' amt-error' : ''}`} role="status">{message.text}</p>}
        </div>
        <div className="amt-foot">
          {tab === 'log' && entries.length > 0 && <button type="button" onClick={() => service.clearLog()}>Clear log</button>}
          <button type="button" onClick={() => host.close()}>Close</button>
        </div>
      </div>
    </div>
  )
}
