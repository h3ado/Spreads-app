/**
 * Entry of the lazily loaded audit implementation: the controllers of each
 * tool, the overlay they draw on, and the dialogs. Nothing here is in the
 * initial bundle; `index.ts` imports this module on first use or shortly after
 * start-up.
 */
import type { FUniver, IDisposable, Univer } from '@univerjs/presets'
import { CalcController } from './calc/controller'
import { getController, setController } from './current'
import { DialogHost, DIALOGS, type DialogName } from './dialogs'
import type { AuditEngine } from './engine'
import { ErrorCheckController } from './errors/controller'
import { EvaluateController } from './evaluate/controller'
import { GoToSpecialController, type GoToRequest } from './gotospecial/controller'
import type { GraphCell, GraphRange } from './graph'
import type { AuditFlags } from './index'
import { NamesController, type NameInput } from './names/controller'
import type { CreateOptions } from './names/logic'
import { SheetOverlay } from './overlay'
import { activeCell, type Engine, formulaOf, notify, selectRanges, sheetsOf, valueOf } from './sheet'
import { ShowFormulasController } from './show-formulas'
import type { AuditStore, CalculationMode, RuleId } from './store'
import { type Direction, type OffSheetGroup, TraceController } from './trace'
import { ErrorCheckingDialog, ErrorOptionsDialog } from './ui/ErrorDialogs'
import { EvaluateDialog } from './ui/EvaluateDialog'
import { GoToSpecialDialog } from './ui/GoToSpecialDialog'
import { ApplyNamesDialog, CreateNamesDialog, NameEditDialog, NameManagerDialog } from './ui/NameDialogs'
import { CalcOptionsDialog, CircularDialog, GoToDialog } from './ui/TraceDialogs'
import { WatchPanel } from './ui/WatchPanel'
import { WATCH_COMPONENT, WatchController } from './watch'
import { parseCellRef, parseRef } from '../whatif/refs'
import { connectAuditEngine } from './worker'

export class AuditError extends Error {}

export class AuditController {
  readonly audit: AuditEngine
  readonly overlay: SheetOverlay
  readonly dialogs: DialogHost
  readonly trace: TraceController
  readonly showFormulas: ShowFormulasController
  readonly errors: ErrorCheckController
  readonly evaluate: EvaluateController
  readonly watch: WatchController
  readonly names: NamesController
  readonly calc: CalcController
  readonly goToSpecial: GoToSpecialController
  private readonly disposables: IDisposable[] = []
  private goToGroup: OffSheetGroup | null = null

  constructor(readonly engine: Engine, readonly store: AuditStore, flags: AuditFlags) {
    const injector = engine.univer.__getInjector()
    const api = engine.univerAPI
    this.audit = connectAuditEngine(injector)
    this.overlay = new SheetOverlay(api)
    this.dialogs = new DialogHost(injector)
    this.trace = new TraceController(engine, this.audit, this.overlay, (group) => {
      this.goToGroup = group
      this.dialogs.close('go-to')
      this.dialogs.open('go-to')
    })
    this.showFormulas = new ShowFormulasController(engine, flags.showFormulas)
    this.evaluate = new EvaluateController(engine, this.audit, this.dialogs)
    this.errors = new ErrorCheckController(engine, store, this.overlay, this.dialogs, (cell) => this.evaluate.open(cell))
    this.watch = new WatchController(engine, store, flags.watchWindow)
    this.names = new NamesController(engine, this.audit, this.dialogs, flags.names)
    this.calc = new CalcController(engine, store, this.dialogs, flags.manual)
    this.goToSpecial = new GoToSpecialController(engine, this.trace, this.dialogs)
    this.disposables.push(
      // Dialogs and panels describe one workbook; a new or opened file must not inherit them.
      api.addEvent(api.Event.WorkbookDisposed, () => this.dialogs.closeAll()),
    )
  }

  dispose(): void {
    this.dialogs.closeAll()
    this.disposables.forEach((d) => d.dispose())
    this.disposables.length = 0
    for (const part of [this.trace, this.showFormulas, this.errors, this.watch, this.names, this.calc]) part.dispose()
    this.overlay.dispose()
  }

  /** Runs a command; anything it throws is shown to the user instead of being lost in a promise. */
  async guard<T>(action: () => T | Promise<T>): Promise<T | undefined> {
    try {
      return await action()
    } catch (error) {
      if (!(error instanceof AuditError)) console.error('[audit]', error)
      notify(this.engine, error instanceof Error ? error.message : String(error), 'error')
      return undefined
    }
  }

  notify(text: string): void {
    notify(this.engine, text, 'success')
  }

  /** The list behind the off-sheet arrow that was clicked. */
  goToItems(): Array<{ label: string; range: GraphRange }> {
    return this.goToGroup ? this.trace.describe(this.goToGroup) : []
  }

  jump(range: GraphRange): void {
    selectRanges(this.engine, [range])
  }

  // ------------------------------------------------------- programmatic entry

  private cell(ref?: string): GraphCell {
    const active = activeCell(this.engine)
    if (!ref) {
      if (!active) throw new AuditError('No cell is selected.')
      return { sheetId: active.sheetId, row: active.row, column: active.column }
    }
    const sheetId = active?.sheetId ?? this.engine.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId() ?? ''
    const cell = parseCellRef(ref, sheetsOf(this.engine), sheetId)
    if (!cell) throw new AuditError(`"${ref}" is not a cell reference.`)
    return cell
  }

  private unitId(): string {
    const unitId = this.engine.univerAPI.getActiveWorkbook()?.getId()
    if (!unitId) throw new AuditError('No workbook is open.')
    return unitId
  }

  /**
   * `window.__audit` in development builds: each tool with A1 references on the active sheet
   * (`Sheet2!B3` for other sheets), for the console and for automated checks.
   */
  readonly api = {
    // Reference graph
    precedents: async (ref?: string, levels = 1) => (await this.audit.trace({ unitId: this.unitId(), cells: [this.cell(ref)], direction: 'precedents', levels: levels || undefined })),
    dependents: async (ref?: string, levels = 1) => (await this.audit.trace({ unitId: this.unitId(), cells: [this.cell(ref)], direction: 'dependents', levels: levels || undefined })),
    graphStats: () => this.audit.stats({ unitId: this.unitId() }),
    // Arrows
    tracePrecedents: async (ref?: string) => this.trace.trace('precedents', ref ? this.cell(ref) : undefined),
    traceDependents: async (ref?: string) => this.trace.trace('dependents', ref ? this.cell(ref) : undefined),
    traceError: async (ref?: string) => this.trace.traceError(ref ? this.cell(ref) : undefined),
    removeArrows: (direction?: Direction) => this.trace.remove(direction),
    arrows: async () => {
      await this.trace.settled()
      return this.trace.state()
    },
    selectPrecedents: (allLevels = false) => this.trace.select('precedents', allLevels),
    selectDependents: (allLevels = false) => this.trace.select('dependents', allLevels),
    overlay: () => {
      this.overlay.flush()
      return this.overlay.metrics()
    },
    // Evaluate Formula
    evaluateFormula: (ref?: string) => this.evaluate.open(ref ? this.cell(ref) : undefined),
    evaluateSteps: (ref?: string) => this.evaluate.steps(this.cell(ref)),
    evaluateState: () => ({ stack: this.evaluate.stack().map((frame) => ({ label: frame.label, text: frame.segments.map((s) => (s.underline ? `«${s.text}»` : s.text)).join('').replace(/»«/g, ''), done: frame.done })), finished: this.evaluate.finished(), canStepIn: this.evaluate.canStepIn(), canStepOut: this.evaluate.canStepOut() }),
    evaluateStep: () => this.evaluate.evaluate(),
    evaluateStepIn: () => this.evaluate.stepIn(),
    evaluateStepOut: () => this.evaluate.stepOut(),
    evaluateRestart: () => this.evaluate.restart(),
    // Watch Window
    openWatchWindow: () => this.watch.open(),
    closeWatchWindow: () => this.watch.close(),
    addWatch: (refs?: string[]) => this.watch.add(refs?.map((ref) => this.cell(ref))),
    deleteWatch: (refs: string[]) => this.watch.remove(refs.map((ref) => this.cell(ref)).map((cell) => `${cell.sheetId}!${cell.row},${cell.column}`)),
    watches: () => this.watch.rows().map(({ sheet, name, address, value, formula }) => ({ sheet, name, address, value, formula })),
    // Error checking
    errorChecking: () => this.errors.open(),
    issues: (sheetId?: string) => this.errors.issues(sheetId).map(({ rule, label, title, detail, formula }) => ({ rule, cell: label, title, detail, formula })),
    currentIssue: () => {
      const issue = this.errors.currentIssue()
      return issue ? { rule: issue.rule, cell: issue.label, title: issue.title, formula: issue.formula } : null
    },
    nextIssue: () => this.errors.next(),
    previousIssue: () => this.errors.previous(),
    ignoreError: (ref?: string) => (ref ? this.errors.ignore(this.cell(ref)) : this.errors.ignoreCurrent()),
    resetIgnoredErrors: () => this.errors.resetIgnored(),
    errorOptions: () => this.errors.options(),
    setErrorRule: (rule: RuleId, on: boolean) => this.errors.setOptions({ rules: { [rule]: on } }),
    setErrorChecking: (on: boolean) => this.errors.setOptions({ checking: on }),
    // Show Formulas
    showFormulas: (on?: boolean) => (on === undefined ? this.showFormulas.toggle() : this.showFormulas.set(on)),
    isShowingFormulas: () => this.showFormulas.isOn(),
    // Names
    nameManager: () => this.names.openManager(),
    names: async () => {
      await this.names.evaluateAll()
      return this.names.rows().map(({ name, kind, refersTo, scopeLabel, comment, value, isError }) => ({ name, kind, refersTo, scope: scopeLabel, comment, value, isError }))
    },
    defineName: (input: { name: string; refersTo: string; scope?: string; comment?: string }) => {
      const scope = input.scope ? this.names.scopes().find((item) => item.label.toLowerCase() === input.scope!.toLowerCase())?.id : undefined
      if (input.scope && !scope) throw new AuditError(`There is no sheet named "${input.scope}".`)
      const existing = this.names.rows('names').find((row) => row.name.toLowerCase() === input.name.toLowerCase() && row.scope === (scope ?? this.names.scopes()[0].id))
      const full: NameInput = { id: existing?.id, name: input.name, refersTo: input.refersTo, scope: scope ?? this.names.scopes()[0].id, comment: input.comment ?? existing?.comment ?? '' }
      return this.names.save(full)
    },
    deleteName: (name: string) => this.names.remove(this.names.rows('names').filter((row) => row.name.toLowerCase() === name.toLowerCase()).map((row) => row.id)),
    validateName: (name: string, scope?: string) => this.names.problem({ name, refersTo: '=1', scope: scope ?? this.names.scopes()[0].id, comment: '' }),
    createNamesFromSelection: (options: CreateOptions) => this.names.createFromSelection(options),
    applyNames: (names?: string[]) => this.names.applyNames(names ?? this.names.namedRanges().map((item) => item.name)),
    useInFormula: (name: string) => this.names.useInFormula(name),
    // Calculation
    calculationMode: () => this.calc.mode(),
    setCalculationMode: (mode: CalculationMode) => this.calc.setMode(mode),
    calculateNow: () => this.calc.calculateNow(),
    calculateSheet: () => this.calc.calculateSheet(),
    isStale: () => this.calc.isStale(),
    calculationStatus: () => this.calc.statusText(),
    iteration: () => this.calc.iteration(),
    setIteration: (settings: { iterativeCalculation: boolean; maxIterations?: number; maxChange?: number }) =>
      this.calc.setIteration({ ...this.calc.iteration(), ...settings }),
    circularReferences: () => this.calc.circular().map((cell) => ({ cell: this.calc.label(cell), groupId: cell.groupId, iterations: cell.iterations, converged: cell.converged })),
    openCircularReferences: () => this.calc.openCircular(),
    // Go To Special
    goToSpecial: (request: GoToRequest) => this.goToSpecial.go(request),
    openGoToSpecial: () => this.goToSpecial.open(),
    // General
    open: (name: DialogName) => this.dialogs.open(name),
    close: (name: DialogName) => this.dialogs.close(name),
    isOpen: (name: DialogName) => this.dialogs.isOpen(name),
    select: (ref: string) => {
      const sheetId = activeCell(this.engine)?.sheetId ?? ''
      const range = parseRef(ref, sheetsOf(this.engine), sheetId)
      if (!range) throw new AuditError(`"${ref}" is not a reference.`)
      return selectRanges(this.engine, [range])
    },
    read: (ref?: string) => {
      const cell = this.cell(ref)
      return { value: valueOf(this.engine, cell), formula: formulaOf(this.engine, cell) }
    },
    controller: () => this,
  }
}

export function startAudit(engine: { univer: Univer; univerAPI: FUniver }, store: AuditStore, flags: AuditFlags): AuditController {
  const controller = new AuditController(engine, store, flags)
  const register = (name: DialogName, component: Parameters<FUniver['registerComponent']>[1]) => engine.univerAPI.registerComponent(DIALOGS[name].key, component)
  const components = [
    register('go-to', GoToDialog),
    register('evaluate', EvaluateDialog),
    register('error-checking', ErrorCheckingDialog),
    register('error-options', ErrorOptionsDialog),
    register('name-manager', NameManagerDialog),
    register('name-edit', NameEditDialog),
    register('create-names', CreateNamesDialog),
    register('apply-names', ApplyNamesDialog),
    register('calc-options', CalcOptionsDialog),
    register('circular', CircularDialog),
    register('go-to-special', GoToSpecialDialog),
    engine.univerAPI.registerComponent(WATCH_COMPONENT, WatchPanel),
  ]
  setController(controller)
  const dispose = controller.dispose.bind(controller)
  controller.dispose = () => {
    components.forEach((component) => component.dispose())
    dispose()
    if (getController() === controller) setController(null)
  }
  return controller
}
