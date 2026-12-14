/**
 * Alerts in the running app: evaluates the active workbook's rules after calculations and
 * edits (debounced), after spreadsheet tests re-run and after scheduled refreshes; fires an
 * in-app toast and a log entry, and a system notification when the user allowed them.
 *
 * Safety:
 * - rule names and messages are plain text (model.ts), shown with textContent only;
 * - the log keeps the rule, the target's address and its value before/after as text, nothing
 *   else from the workbook; it lives in memory for this session only;
 * - a system notification carries only the rule name, the target address and the displayed
 *   value (≤ 100 characters, notify.ts), never the message;
 * - a workbook not started here (file, stored data, shared) sends no system notification
 *   until the user allows it for that workbook (session only, a trust bar like "Enable scripts").
 */
import type { FUniver, Workbook } from '@univerjs/presets'
import { CommandType } from '@univerjs/presets'
import type { ChecksSummary } from '../checks/model'
import { onScheduledRun, setBackgroundNeed } from '../schedule/events'
import { authoredHere, describeProvenance, provenanceOf } from '../security/provenance'
import { hideNotice, showNotice } from '../security/notice'
import type { KeyedResourceStore, KeyedStoreEvent } from '../util/keyed-resource'
import { type AlertValue, type RuleState, step, valueText } from './evaluate'
import { type AlertRule, cleanText, describeCondition, MAX_MESSAGE, newRuleId } from './model'
import { notificationText, notifyPreference, permissionState, sendSystemNotification, desktopAlerts } from './notify'
import { setUnseenAlerts } from './status'
import { cellAddress, firstCell, splitSheetRef } from './target'

const ERRORS = new Set(['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A', '#SPILL!', '#CALC!', '#GETTING_DATA', '#CYCLE!', '#CONNECT!', '#BLOCKED!', '#FIELD!', '#UNKNOWN!', '#BUSY!'])
const MAX_LOG = 200
const DISPLAY_CHARS = 100

export interface AlertLogEntry {
  id: number
  at: number
  ruleId: string
  ruleName: string
  /** Where: "Sheet1!A1", "Revenue (Sheet1!B5)", "Test: Totals tie". */
  target: string
  before: string
  after: string
  message: string | null
  /** A system notification was shown (or why not). */
  notified: 'yes' | 'off' | 'blocked' | 'workbook'
}

/** The checks feature's results (src/checks/current.ts), when installed. */
export interface ChecksPort {
  results(): ChecksSummary
  subscribe?(listener: () => void): () => void
  rules?(unitId: string): Array<{ id: string; name: string }>
}

export interface AlertsServiceOptions {
  checks(): ChecksPort | null
  /** Wait after the last change, ms (default 150). */
  delay?: number
  now?(): number
  /** In-app toast (default: Univer's message). */
  toast?(text: string): void
  /** A system notification; returns whether one was shown (tests replace it). */
  notify?(title: string, body: string, ruleId: string): boolean
  /** Whether system notifications are on for this computer (preference and permission). */
  notificationsOn?(): boolean
}

interface Reading {
  value: AlertValue
  display: string
  address: string
}

export class AlertsService {
  private readonly states = new Map<string, Map<string, RuleState>>()
  private readonly log: AlertLogEntry[] = []
  private logId = 0
  private unseen = 0
  private readonly listeners = new Set<() => void>()
  private version = 0
  private timer: ReturnType<typeof setTimeout> | null = null
  private readonly stops: Array<() => void> = []
  /** Workbooks whose alerts may send system notifications this session (beyond those started here). */
  private readonly notifyAllowed = new Set<string>()
  /** Workbooks already asked this session (the bar shows once). */
  private readonly asked = new Set<string>()
  /** The log tab is on screen: new entries are seen at once. */
  watchingLog = false
  readonly delay: number
  /** Evaluations so far (tests). */
  evaluations = 0

  constructor(private readonly api: FUniver, readonly store: KeyedResourceStore<AlertRule>, private readonly options: AlertsServiceOptions) {
    this.delay = options.delay ?? 150
    this.stops.push(store.subscribe((event) => this.onStore(event)))
    const commands = api.addEvent(api.Event.CommandExecuted, ({ id, type }) => {
      if (type !== CommandType.MUTATION || !this.hasRules()) return
      if (id.startsWith('sheet.mutation.') || id.startsWith('formula.mutation.')) this.schedule()
    })
    this.stops.push(() => commands.dispose())
    try {
      const calc = api.getFormula().calculationResultApplied(() => {
        if (this.hasRules()) this.schedule()
      })
      this.stops.push(() => calc.dispose())
    } catch {
      // No formula engine (a headless test): edits still trigger evaluation.
    }
    this.stops.push(onScheduledRun(() => this.schedule()))
    const desktop = desktopAlerts()
    if (desktop) this.stops.push(desktop.onActivate((id) => this.activate(id)))
    this.hookChecks()
  }

  private hookedChecks: ChecksPort | null = null
  hookChecks(): void {
    const checks = this.options.checks()
    if (!checks?.subscribe || checks === this.hookedChecks) return
    this.hookedChecks = checks
    this.stops.push(checks.subscribe(() => {
      if (this.hasRules()) this.schedule()
    }))
  }

  // ------------------------------------------------------------ state for the UI

  readonly subscribe = (listener: () => void): (() => void) => {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  readonly getVersion = (): number => this.version

  private bump(): void {
    this.version++
    for (const listener of [...this.listeners]) listener()
  }

  activeUnitId(): string | null {
    return this.api.getActiveWorkbook()?.getId() ?? null
  }

  rules(unitId = this.activeUnitId()): AlertRule[] {
    return unitId ? this.store.list(unitId).map(([, rule]) => rule) : []
  }

  hasRules(unitId = this.activeUnitId()): boolean {
    return !!unitId && this.store.list(unitId).length > 0
  }

  entries(): AlertLogEntry[] {
    return [...this.log].reverse()
  }

  unseenCount(): number {
    return this.unseen
  }

  markSeen(): void {
    if (!this.unseen) return
    this.unseen = 0
    setUnseenAlerts(0)
    this.bump()
  }

  clearLog(): void {
    this.log.length = 0
    this.markSeen()
    this.bump()
  }

  /** The spreadsheet tests of the active workbook, for the target picker. */
  checks(): Array<{ id: string; name: string }> {
    const unitId = this.activeUnitId()
    const checks = this.options.checks()
    if (!unitId || !checks) return []
    if (checks.rules) return checks.rules(unitId)
    return checks.results().results.map((r) => ({ id: r.id, name: r.name }))
  }

  // ------------------------------------------------------------ editing

  /** Saves a rule (new or edited) as one undo step. Returns an error message, or null. */
  save(rule: Omit<AlertRule, 'id'> & { id?: string }): string | null {
    const unitId = this.activeUnitId()
    if (!unitId) return 'No workbook is open.'
    const id = rule.id ?? newRuleId()
    const clean: AlertRule = { ...rule, id, name: cleanText(rule.name, 80) || 'Alert' }
    if (rule.message !== undefined) {
      const message = cleanText(rule.message, MAX_MESSAGE)
      if (message) clean.message = message
      else delete clean.message
    }
    const existed = !!this.store.get(unitId, id)
    this.store.set(unitId, id, clean, { label: `${existed ? 'Edit' : 'Add'} alert ${clean.name}` })
    return null
  }

  remove(id: string): void {
    const unitId = this.activeUnitId()
    const rule = unitId ? this.store.get(unitId, id) : null
    if (unitId && rule) this.store.set(unitId, id, null, { label: `Delete alert ${rule.name}` })
  }

  setEnabled(id: string, enabled: boolean): void {
    const unitId = this.activeUnitId()
    const rule = unitId ? this.store.get(unitId, id) : null
    if (!unitId || !rule) return
    const next: AlertRule = { ...rule }
    if (enabled) delete next.enabled
    else next.enabled = false
    this.store.set(unitId, id, next, { label: `${enabled ? 'Turn on' : 'Turn off'} alert ${rule.name}` })
  }

  private onStore(event: KeyedStoreEvent): void {
    if (event.type === 'unloaded') {
      this.states.delete(event.unitId)
      this.notifyAllowed.delete(event.unitId)
      hideNotice(`alerts:${event.unitId}`)
    } else if (event.type === 'changed' && event.definitionChanged) {
      // A new or edited rule starts from the value it sees now (its baseline): no alert for the
      // past. Taken at once, not after the debounce, so an edit made right after saving counts.
      this.states.get(event.unitId)?.delete(event.id)
      this.baseline(event.unitId, event.id)
    }
    setBackgroundNeed('alerts', this.hasRules())
    this.bump()
    this.schedule()
  }

  // ------------------------------------------------------------ system notifications

  /** Whether this workbook's alerts may send system notifications (started here, or allowed this session). */
  notificationsTrusted(unitId = this.activeUnitId()): boolean {
    return !!unitId && (authoredHere(unitId) || this.notifyAllowed.has(unitId))
  }

  allowNotifications(unitId = this.activeUnitId()): void {
    if (!unitId) return
    this.notifyAllowed.add(unitId)
    hideNotice(`alerts:${unitId}`)
    this.bump()
  }

  private notificationsOn(): boolean {
    return this.options.notificationsOn ? this.options.notificationsOn() : notifyPreference() && permissionState() === 'granted'
  }

  private askForWorkbook(unitId: string): void {
    if (this.asked.has(unitId) || typeof document === 'undefined') return
    this.asked.add(unitId)
    showNotice({
      key: `alerts:${unitId}`,
      message: `An alert in this workbook fired. This workbook was ${describeProvenance(provenanceOf(unitId))}, so its alerts show only inside the app until you allow system notifications for it.`,
      enableLabel: 'Allow notifications',
      onEnable: () => this.allowNotifications(unitId),
    })
  }

  // ------------------------------------------------------------ evaluation

  /** Records a rule's current value as its starting point, without firing. */
  private baseline(unitId: string, ruleId: string): void {
    const rule = this.store.get(unitId, ruleId)
    const workbook = this.workbook(unitId)
    if (!rule || rule.enabled === false || !workbook) return
    try {
      const states = this.states.get(unitId) ?? new Map<string, RuleState>()
      this.states.set(unitId, states)
      states.set(ruleId, step(rule, undefined, this.read(workbook, rule).value, this.options.now?.() ?? Date.now()).state)
    } catch {
      // The next evaluation takes the baseline instead.
    }
  }

  /** Evaluates soon (debounced). */
  schedule(): void {
    if (this.timer !== null) clearTimeout(this.timer)
    this.timer = setTimeout(() => {
      this.timer = null
      this.evaluate()
    }, this.delay)
  }

  /** Evaluates every enabled rule of the active workbook now; returns the entries it logged. */
  evaluate(): AlertLogEntry[] {
    const unitId = this.activeUnitId()
    if (!unitId) return []
    this.hookChecks()
    this.evaluations++
    const workbook = this.workbook(unitId)
    if (!workbook) return []
    const states = this.states.get(unitId) ?? new Map<string, RuleState>()
    this.states.set(unitId, states)
    const now = this.options.now?.() ?? Date.now()
    const fired: AlertLogEntry[] = []
    const live = new Set<string>()
    for (const rule of this.rules(unitId)) {
      if (rule.enabled === false) {
        states.delete(rule.id)
        continue
      }
      live.add(rule.id)
      const reading = this.read(workbook, rule)
      const result = step(rule, states.get(rule.id), reading.value, now)
      states.set(rule.id, result.state)
      if (!result.fire) continue
      fired.push(this.fire(unitId, rule, reading, result.before))
    }
    for (const id of [...states.keys()]) if (!live.has(id)) states.delete(id)
    if (fired.length) this.bump()
    return fired
  }

  private fire(unitId: string, rule: AlertRule, reading: Reading, before: AlertValue): AlertLogEntry {
    const display = cleanText(reading.display, DISPLAY_CHARS)
    let notified: AlertLogEntry['notified'] = 'off'
    if (this.notificationsOn()) {
      if (!this.notificationsTrusted(unitId)) {
        notified = 'workbook'
        this.askForWorkbook(unitId)
      } else {
        const text = notificationText(rule.name, reading.address, display)
        const sent = this.options.notify ? this.options.notify(text.title, text.body, rule.id) : sendSystemNotification(text, rule.id, () => this.activate(rule.id))
        notified = sent ? 'yes' : 'blocked'
      }
    }
    const entry: AlertLogEntry = {
      id: ++this.logId,
      at: this.options.now?.() ?? Date.now(),
      ruleId: rule.id,
      ruleName: rule.name,
      target: reading.address,
      before: cleanText(valueText(before), DISPLAY_CHARS),
      after: display,
      message: rule.message ?? null,
      notified,
    }
    this.log.push(entry)
    if (this.log.length > MAX_LOG) this.log.splice(0, this.log.length - MAX_LOG)
    if (!this.watchingLog) {
      this.unseen++
      setUnseenAlerts(this.unseen)
    }
    const text = `Alert: ${rule.name} — ${reading.address} ${describeCondition(rule.condition)} (now ${display})${rule.message ? `. ${rule.message}` : ''}`
    if (this.options.toast) this.options.toast(text)
    else this.api.showMessage({ content: text, type: 'warning' as never, duration: 6000 })
    return entry
  }

  private workbook(unitId: string): Workbook | null {
    const book = this.api.getActiveWorkbook()
    return book && book.getId() === unitId ? book.getWorkbook() : null
  }

  /** Resolves a rule's target to a sheet cell (null for spreadsheet tests or a missing name/sheet). */
  resolveCell(rule: AlertRule, workbook = this.workbook(this.activeUnitId() ?? '')): { sheetId: string; sheetName: string; row: number; column: number } | null {
    if (!workbook) return null
    if (rule.target.kind === 'cell') {
      if (rule.target.lost) return null
      const sheet = workbook.getSheetBySheetId(rule.target.sheetId)
      return sheet ? { sheetId: rule.target.sheetId, sheetName: sheet.getName(), row: rule.target.row, column: rule.target.column } : null
    }
    if (rule.target.kind === 'name') {
      const name = this.api.getActiveWorkbook()?.getDefinedName(rule.target.name)
      if (!name) return null
      const { sheet: sheetName, ref } = splitSheetRef(name.getFormulaOrRefString())
      const cell = firstCell(ref)
      const sheet = sheetName ? workbook.getSheets().find((s) => s.getName().toLowerCase() === sheetName.toLowerCase()) : workbook.getActiveSheet()
      return cell && sheet ? { sheetId: sheet.getSheetId(), sheetName: sheet.getName(), row: cell.row, column: cell.column } : null
    }
    return null
  }

  /** The target's value now, as the rule sees it, and how it shows. */
  read(workbook: Workbook, rule: AlertRule): Reading {
    if (rule.target.kind === 'check') {
      const checkId = rule.target.checkId
      const result = this.options.checks()?.results().results.find((r) => r.id === checkId)
      const name = this.checks().find((c) => c.id === checkId)?.name ?? result?.name ?? checkId
      const address = `Test: ${cleanText(name, 80)}`
      if (!result || result.status === 'off') return { value: null, display: '(not run)', address }
      if (result.status === 'invalid') return { value: { error: '#INVALID' }, display: 'Cannot run', address }
      const value = result.status === 'pass'
      return { value, display: value ? 'TRUE' : 'FALSE', address }
    }
    const cell = this.resolveCell(rule, workbook)
    const label = rule.target.kind === 'name' ? rule.target.name : ''
    if (!cell) {
      const address = rule.target.kind === 'name' ? `${label} (missing)` : rule.target.kind === 'cell' && rule.target.lost ? '#REF! (deleted cell)' : '(deleted sheet)'
      return { value: { error: '#REF!' }, display: '#REF!', address }
    }
    const where = cellAddress(cell.sheetName, cell.row, cell.column)
    const address = label ? `${label} (${where})` : where
    const sheet = workbook.getSheetBySheetId(cell.sheetId)
    let raw = sheet?.getCellRaw(cell.row, cell.column)
    if (raw?.v === undefined || raw?.v === null) raw = sheet?.getCell(cell.row, cell.column) ?? raw
    const v = raw?.v
    let value: AlertValue
    if (v === undefined || v === null || v === '') value = null
    else if (raw?.t === 3) value = v === 1 || v === true || v === 'TRUE'
    else if (typeof v === 'number' || typeof v === 'boolean') value = v
    else value = ERRORS.has(String(v)) ? { error: String(v) } : String(v)
    let display = valueText(value)
    try {
      const text = this.api.getActiveWorkbook()?.getSheetBySheetId(cell.sheetId)?.getRange(cell.row, cell.column).getDisplayValue()
      if (typeof text === 'string' && value !== null) display = text
    } catch {
      // Display formatting unavailable: the plain value.
    }
    return { value, display: cleanText(display, DISPLAY_CHARS), address }
  }

  /** A notification was clicked: show the window's workbook at the rule's target. */
  activate(ruleId: string): void {
    const unitId = this.activeUnitId()
    const rule = unitId ? this.store.get(unitId, ruleId) : null
    if (!rule) return
    const cell = this.resolveCell(rule)
    if (!cell) return
    const book = this.api.getActiveWorkbook()
    const sheet = book?.getSheetBySheetId(cell.sheetId)
    if (!sheet) return
    try {
      sheet.activate()
      ;(sheet.getRange(cell.row, cell.column) as unknown as { activate(): void }).activate()
    } catch {
      // The sheet may be hidden or protected: focusing the window is enough.
    }
  }

  dispose(): void {
    if (this.timer !== null) clearTimeout(this.timer)
    this.stops.forEach((stop) => stop())
    this.listeners.clear()
    for (const unitId of this.asked) hideNotice(`alerts:${unitId}`)
    setBackgroundNeed('alerts', false)
  }
}

