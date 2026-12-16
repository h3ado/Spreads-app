/**
 * The finance tools, loaded on first use: the Model Check panel, refreshing market
 * data, opening templates, finance number formats and colour by type.
 */
import type { FUniver, IDisposable, Injector, Univer } from '@univerjs/presets'
import { appLocale } from '../app/locale'
import { ICommandService } from '@univerjs/presets'
import { documentOpener } from '../app/documents'
import { circularCells, MODEL_RULES, type ModelCheckResult, type ModelFinding, type ModelRule } from '../audit/model-check'
import { cellLabel, formulaOf, goTo, notify, selectedRanges } from '../audit/sheet'
import { connectAuditEngine } from '../audit/worker'
import { applyNumberFormat, colourByType, FINANCE_FORMATS, FORMAT_PRESETS, formatById, targetRanges } from './format'
import { applyPresentationStyle } from './presentation'
import { getPrintActions } from '../print/current'
import type { MarketDataHost } from './market/host'
import { ModelCheckPanel } from './ModelCheckPanel'
import { findingId, type FinanceStore, SET_ALLOW_LIST_MUTATION, SET_IGNORED_FINDINGS_MUTATION } from './store'
import { templateById } from './templates'
import { applyIntegrityFix } from './integrity/apply'
import { ruleSetting } from './integrity/engine'
import type { IntegrityStatus, IntegrityStatusState } from './integrity/status'
import type { IntegrityStore } from './integrity/store'
import type { IntegrityFinding, IntegrityRuleId, IntegritySettings, IntegritySeverity } from './integrity/types'
import type { IntegrityFindingView } from './integrity/ui/IntegritySection'
import './finance.css'

export const MODEL_CHECK_COMPONENT = 'finance-model-check-panel'
const SIDEBAR_ID = 'finance-model-check'

type Engine = { univer: Univer; univerAPI: FUniver }

export interface FindingView extends ModelFinding {
  id: string
  label: string
  ignored: boolean
}

export interface ModelCheckView {
  running: boolean
  error: string | null
  result: ModelCheckResult | null
  findings: FindingView[]
  scope: 'workbook' | 'sheet'
  rules: Record<ModelRule, boolean>
  showIgnored: boolean
  allow: number[]
  integrity: IntegrityStatusState | null
  integrityFindings: IntegrityFindingView[]
  integritySettings: IntegritySettings
}

export interface IntegrityLink {
  status: IntegrityStatus
  store: IntegrityStore
}

export class FinanceController {
  private readonly disposables: IDisposable[] = []
  private readonly listeners = new Set<() => void>()
  private sidebar: IDisposable | null = null
  private version = 0
  private runId = 0
  view: ModelCheckView = {
    running: false,
    error: null,
    result: null,
    findings: [],
    scope: 'workbook',
    rules: Object.fromEntries(MODEL_RULES.map((rule) => [rule, true])) as Record<ModelRule, boolean>,
    showIgnored: false,
    allow: [],
    integrity: null,
    integrityFindings: [],
    integritySettings: { version: 1, rules: {}, ignored: [] },
  }

  constructor(private readonly engine: Engine, private readonly store: FinanceStore, private readonly host: MarketDataHost, private readonly integrity: IntegrityLink | null = null) {
    const api = engine.univerAPI
    if (integrity) {
      this.disposables.push(
        { dispose: integrity.status.subscribe(() => this.decorateIntegrity()) },
        { dispose: integrity.store.subscribe(() => this.decorateIntegrity()) },
      )
      this.decorateIntegrity()
    }
    this.disposables.push(
      { dispose: store.subscribe((event) => {
        if (event.type === 'ignored' || event.type === 'allow') this.decorate()
      }) },
      api.addEvent(api.Event.WorkbookDisposed, () => this.closeModelCheck()),
    )
  }

  private get injector(): Injector {
    return this.engine.univer.__getInjector()
  }

  dispose(): void {
    this.closeModelCheck()
    this.disposables.forEach((d) => d.dispose())
    this.disposables.length = 0
    this.listeners.clear()
  }

  /** Runs a menu action, turning failures into a message instead of an unhandled rejection. */
  async guard<T>(action: () => T | Promise<T>): Promise<T | undefined> {
    try {
      return await action()
    } catch (error) {
      notify(this.engine, error instanceof Error ? error.message : String(error), 'error')
      return undefined
    }
  }

  readonly subscribe = (listener: () => void): (() => void) => {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  getVersion = (): number => this.version

  private emit(): void {
    this.version++
    for (const listener of [...this.listeners]) listener()
  }

  private unitId(): string {
    const id = this.engine.univerAPI.getActiveWorkbook()?.getId()
    if (!id) throw new Error('No workbook is open.')
    return id
  }

  // ------------------------------------------------------------- market data

  async refreshMarketData(): Promise<{ refreshed: number; failed: number }> {
    const unitId = this.unitId()
    const keys = this.host.keysOf(unitId)
    if (!keys.length) {
      notify(this.engine, 'This workbook has no STOCKHISTORY, STOCKQUOTE or FXRATE results to refresh.', 'info')
      return { refreshed: 0, failed: 0 }
    }
    notify(this.engine, `Refreshing ${keys.length} market-data request${keys.length === 1 ? '' : 's'}…`, 'info')
    const result = await this.host.refresh(unitId, keys)
    this.report(result)
    return result
  }

  async refreshSelection(): Promise<{ refreshed: number; failed: number }> {
    const unitId = this.unitId()
    const keys = [...new Set(selectedRanges(this.engine).flatMap((range) => this.host.keysIn(unitId, range.sheetId, range)))]
    if (!keys.length) {
      notify(this.engine, 'The selection has no STOCKHISTORY, STOCKQUOTE, FXRATE, FXCONVERT or FUNDAMENTAL formulas.', 'info')
      return { refreshed: 0, failed: 0 }
    }
    const result = await this.host.refresh(unitId, keys)
    this.report(result)
    return result
  }

  private report(result: { refreshed: number; failed: number; messages: string[] }): void {
    if (result.failed) notify(this.engine, `${result.refreshed} refreshed, ${result.failed} failed: ${result.messages[0] ?? ''}`, 'warning')
    else notify(this.engine, `Refreshed ${result.refreshed} market-data request${result.refreshed === 1 ? '' : 's'}.`, 'success')
  }

  // ------------------------------------------------------------- model check

  openModelCheck(): void {
    if (!this.sidebar) {
      if (!this.engine.univerAPI.getActiveWorkbook()) return
      this.sidebar = this.engine.univerAPI.openSidebar({
        id: SIDEBAR_ID,
        header: { title: 'Model Check' },
        children: { label: MODEL_CHECK_COMPONENT },
        width: 440,
        onClose: () => {
          this.sidebar = null
        },
      })
    }
    void this.runModelCheck()
  }

  closeModelCheck(): void {
    const sidebar = this.sidebar
    this.sidebar = null
    sidebar?.dispose()
  }

  isModelCheckOpen(): boolean {
    return !!this.sidebar
  }

  setScope(scope: 'workbook' | 'sheet'): void {
    this.view = { ...this.view, scope }
    void this.runModelCheck()
  }

  setRule(rule: ModelRule, on: boolean): void {
    this.view = { ...this.view, rules: { ...this.view.rules, [rule]: on } }
    void this.runModelCheck()
  }

  setShowIgnored(show: boolean): void {
    this.view = { ...this.view, showIgnored: show }
    this.decorate()
  }

  /** Runs the check in the formula worker over the reference graph (and the integrity checks beside it). */
  async runModelCheck(): Promise<ModelCheckResult | null> {
    const unitId = this.unitId()
    void this.integrity?.status.run()
    const run = ++this.runId
    const sheetId = this.engine.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId()
    this.view = { ...this.view, running: true, error: null, allow: this.store.allowList(unitId) }
    this.emit()
    try {
      const result = await connectAuditEngine(this.injector).modelCheck({
        unitId,
        allow: this.store.allowList(unitId),
        rules: this.view.rules,
        circular: circularCells(this.injector, unitId),
        ...(this.view.scope === 'sheet' && sheetId ? { sheetIds: [sheetId] } : {}),
      })
      if (run !== this.runId) return result
      this.view = { ...this.view, running: false, result }
      this.decorate()
      return result
    } catch (error) {
      if (run === this.runId) {
        this.view = { ...this.view, running: false, error: error instanceof Error ? error.message : String(error) }
        this.emit()
      }
      return null
    }
  }

  /** Labels and ignore marks for the last result. */
  private decorate(): void {
    const unitId = this.engine.univerAPI.getActiveWorkbook()?.getId()
    if (!unitId || !this.view.result) {
      this.emit()
      return
    }
    const ignored = new Set(this.store.get(unitId).ignored)
    const sheetId = this.engine.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId()
    const findings = this.view.result.findings.map((finding): FindingView => {
      const id = findingId(finding.rule, finding.sheetId, finding.row, finding.column)
      return { ...finding, id, label: cellLabel(this.engine, finding, sheetId), ignored: ignored.has(id) }
    })
    this.view = { ...this.view, findings, allow: this.store.allowList(unitId) }
    this.emit()
  }

  select(finding: ModelFinding | IntegrityFinding): void {
    goTo(this.engine, finding)
  }

  // ------------------------------------------------------------- integrity

  /** Labels and ignore marks for the background check's last result. */
  private decorateIntegrity(): void {
    const link = this.integrity
    if (!link) return
    const state = link.status.getSnapshot()
    const unitId = this.engine.univerAPI.getActiveWorkbook()?.getId()
    const settings = unitId ? link.store.get(unitId) : { version: 1 as const, rules: {}, ignored: [] }
    const ignored = new Set(settings.ignored)
    const sheetId = this.engine.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId()
    const findings = state.result && state.unitId === unitId
      ? state.result.findings.map((finding) => ({ ...finding, label: cellLabel(this.engine, finding, sheetId), ignored: ignored.has(finding.id) }))
      : []
    this.view = { ...this.view, integrity: state, integrityFindings: findings, integritySettings: settings }
    this.emit()
  }

  /** Applies a finding's quick fix as one undo step; the background check runs again shortly after. */
  applyIntegrityFix(finding: IntegrityFinding): void {
    if (!finding.fix) return
    applyIntegrityFix(this.injector, this.engine.univerAPI, finding.fix)
    notify(this.engine, `Applied: ${finding.fix.label}.`, 'success')
    this.integrity?.status.schedule(400)
  }

  setIntegrityIgnored(finding: IntegrityFinding, ignore: boolean): void {
    this.integrity?.store.setIgnored(this.unitId(), [finding.id], ignore)
  }

  setIntegrityRule(rule: IntegrityRuleId, change: { enabled?: boolean; severity?: IntegritySeverity }): void {
    const link = this.integrity
    if (!link) return
    const unitId = this.unitId()
    link.store.setRule(unitId, rule, change, ruleSetting(link.store.get(unitId), rule))
  }

  /** Ignores (or stops ignoring) findings; saved with the workbook. */
  setIgnored(ids: string[], ignore: boolean): void {
    const unitId = this.unitId()
    const current = new Set(this.store.get(unitId).ignored)
    for (const id of ids) {
      if (ignore) current.add(id)
      else current.delete(id)
    }
    this.injector.get(ICommandService).syncExecuteCommand(SET_IGNORED_FINDINGS_MUTATION, { unitId, ignored: [...current] })
  }

  /** The numbers the hard-coded check lets through; null restores the default list. Saved with the workbook. */
  setAllowList(allow: number[] | null): void {
    const unitId = this.unitId()
    this.injector.get(ICommandService).syncExecuteCommand(SET_ALLOW_LIST_MUTATION, { unitId, allow })
    void this.runModelCheck()
  }

  // ------------------------------------------------------------- formatting

  private active() {
    const fWorkbook = this.engine.univerAPI.getActiveWorkbook()
    const fSheet = fWorkbook?.getActiveSheet()
    if (!fWorkbook || !fSheet) throw new Error('No workbook is open.')
    const selection = (fSheet.getSelection()?.getActiveRangeList() ?? []).map((range) => range.getRange())
    return { unitId: fWorkbook.getId(), sheetId: fSheet.getSheetId(), worksheet: fSheet.getSheet(), selection }
  }

  applyFormat(id: string): number {
    const format = formatById(id)
    if (!format) throw new Error(`Unknown format "${id}".`)
    const { unitId, sheetId, worksheet, selection } = this.active()
    const count = applyNumberFormat(this.injector, unitId, sheetId, targetRanges(worksheet, selection, false), format.pattern)
    if (count && 'note' in format && format.note) notify(this.engine, format.note, 'info')
    return count
  }

  /** Finance › Number Format › Presentation Style: the selection (or the used range for one cell), one undo step. */
  presentationStyle(): { headerRow: number | null; totalRows: number[]; numbersFormatted: number; printArea: string | null } | null {
    const { unitId, sheetId, worksheet, selection } = this.active()
    const [range] = targetRanges(worksheet, selection.slice(0, 1))
    if (!range) return null
    const print = getPrintActions()
    const result = applyPresentationStyle(this.injector, unitId, sheetId, range, print?.settings ? { current: print.settings(unitId, sheetId) } : null)
    if (result) notify(this.engine, `Presentation style applied${result.totalRows.length ? `: ${result.totalRows.length} total row${result.totalRows.length === 1 ? '' : 's'} underlined` : ''}${result.printArea ? `, print area ${result.printArea}` : ''}.`, 'info')
    return result && { headerRow: result.headerRow, totalRows: result.totalRows, numbersFormatted: result.numbersFormatted, printArea: result.printArea }
  }

  colourByType(): { input: number; formula: number; link: number } {
    const { unitId, sheetId, worksheet, selection } = this.active()
    const counts = colourByType(this.injector, unitId, sheetId, targetRanges(worksheet, selection), (row, column) => formulaOf(this.engine, { sheetId, row, column }, unitId))
    const total = counts.input + counts.formula + counts.link
    notify(this.engine, total ? `Coloured ${counts.input} inputs blue, ${counts.formula} formulas black and ${counts.link} links to other sheets green.` : 'Nothing to colour: no numbers or formulas here.', 'info')
    return counts
  }

  // ------------------------------------------------------------- templates

  openTemplate(id: string): boolean {
    const template = templateById(id)
    if (!template) throw new Error(`Unknown template "${id}".`)
    const data = template.build()
    const open = documentOpener()
    if (open) return open(data, template.title)
    // No app shell (a bare grid): replace the workbook directly.
    const api = this.engine.univerAPI
    const current = api.getActiveWorkbook()
    if (current) api.disposeUnit(current.getId())
    api.createWorkbook({ ...data, locale: appLocale(data), id: `workbook-${Date.now()}` })
    return true
  }

  /** For tests and the console in development builds (`window.__finance`). */
  readonly api = {
    refreshMarketData: () => this.refreshMarketData(),
    refreshSelection: () => this.refreshSelection(),
    openModelCheck: () => this.openModelCheck(),
    closeModelCheck: () => this.closeModelCheck(),
    modelCheck: async () => {
      const result = await this.runModelCheck()
      return result && { ...result, findings: this.view.findings.map(({ id, rule, severity, label, reason, ignored }) => ({ id, rule, severity, label, reason, ignored })) }
    },
    ignore: (ids: string[], ignore = true) => this.setIgnored(ids, ignore),
    setAllowList: (allow: number[] | null) => this.setAllowList(allow),
    applyFormat: (id: string) => this.applyFormat(id),
    formats: () => [...FINANCE_FORMATS, ...FORMAT_PRESETS].map(({ id, label, pattern }) => ({ id, label, pattern })),
    presentationStyle: () => this.presentationStyle(),
    colourByType: () => this.colourByType(),
    openTemplate: (id: string) => this.openTemplate(id),
    marketKeys: () => this.host.keysOf(this.unitId()),
    state: () => this.store.get(this.unitId()),
    /** Runs the integrity checks now: counts and findings as the panel lists them. */
    integrity: async () => {
      const result = await this.integrity?.status.run()
      this.decorateIntegrity()
      return result ? { counts: result.counts, formulas: result.formulas, ms: result.ms, truncated: result.truncated, findings: this.view.integrityFindings.map(({ id, rule, severity, label, message, ignored, fix }) => ({ id, rule, severity, label, message, ignored, fix: fix?.label ?? null })) } : null
    },
    integrityStatus: () => {
      const state = this.integrity?.status.getSnapshot()
      return state ? { running: state.running, stale: state.stale, counts: state.result?.counts ?? null } : null
    },
    integrityFix: (id: string) => {
      const finding = this.view.integrityFindings.find((f) => f.id === id)
      if (!finding) throw new Error(`No integrity finding ${id}.`)
      this.applyIntegrityFix(finding)
    },
    integritySettings: () => this.integrity?.store.get(this.unitId()) ?? null,
    setIntegrityRule: (rule: IntegrityRuleId, change: { enabled?: boolean; severity?: IntegritySeverity }) => this.setIntegrityRule(rule, change),
    /**
     * Builds a three-statement model (Finance › Build Model) with the dialog's defaults changed by
     * `overrides` (shallow; `timeline` replaces the whole timeline choice). Returns where it went.
     */
    buildThreeStatement: async (overrides: Partial<import('./templates/three-statement').ThreeStatementOptions> = {}) => {
      const { buildThreeStatement, defaultOptions } = await import('./templates/three-statement')
      const model = await buildThreeStatement(this.engine.univerAPI, { ...defaultOptions(), ...overrides })
      return { unitId: model.unitId, timeline: model.timeline, sheets: model.sheets, rows: model.rows, names: model.names, scenarioDrivers: model.scenarioDrivers }
    },
    controller: () => this,
  }
}

export function startFinance(engine: Engine, store: FinanceStore, host: MarketDataHost, integrity: IntegrityLink | null = null): FinanceController {
  const controller = new FinanceController(engine, store, host, integrity)
  current = controller
  const component = engine.univerAPI.registerComponent(MODEL_CHECK_COMPONENT, () => <ModelCheckPanel controller={controller} />)
  const dispose = controller.dispose.bind(controller)
  controller.dispose = () => {
    component.dispose()
    dispose()
    if (current === controller) current = null
  }
  return controller
}

let current: FinanceController | null = null
export const currentFinance = (): FinanceController | null => current
