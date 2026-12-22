/**
 * The assistant's lazily loaded part: the session, the side panel, and the grid
 * preview of proposed changes. `index.ts` imports this the first time the panel is
 * opened, so none of it is in the initial bundle.
 */
import type { FUniver, IDisposable, Univer } from '@univerjs/presets'
import { ICommandService, IUndoRedoService } from '@univerjs/presets'
import { formatRange } from './a1'
import { AuditRunner, auditNotebook } from './agent/audit'
import type { Limits } from './agent/budget'
import { type ApprovalMode, TaskRunner } from './agent/runner'
import { setAssistant } from './current'
import { appFeatures } from './glue'
import type { ActionId } from './actions'
import { gatherErrorContext } from './actions/context'
import { insertNoteSheet } from './actions/notes'
import { AssistantSession, type Decision, type Proposal, type SendOptions } from './loop'
import type { WorkbookContext } from './request'
import type { SheetRange } from './tools/features'
import type { ToolContext } from './tools/read'
import { usedRange } from './tools/workbook'
import { type AiStatus, type AiTransport, httpTransport } from './transport'
import { AssistantHeader } from './ui/Header'
import { AssistantPanel } from './ui/Panel'
import { ReviewConsent } from './consent'
import { conversationRefs, type LinkTarget, rememberRefs } from './review/links'
import { buildExplainPayload, framePayload } from './review/payload'
import { describeProvenance, provenanceOf } from '../security/provenance'
import { hideNotice, showNotice } from '../security/notice'
import { SET_NOTEBOOK_MUTATION, type SetNotebookParams } from '../notebook/store'
import { nameUndoEntry } from '../history/undo/recorder'
import { isOfflineError, onConnectivityChange } from '../app/offline'

export const PANEL_COMPONENT_KEY = 'ai-assistant-panel'
export const HEADER_COMPONENT_KEY = 'ai-assistant-header'
const SIDEBAR_ID = 'ai-assistant-sidebar'

export class AssistantController {
  readonly session: AssistantSession
  /** Task mode ("Run a task…", src/ai/agent): a plan, then steps with self-checks. */
  readonly task: TaskRunner
  /** "Audit this model" (src/ai/agent/audit.ts). */
  readonly audit: AuditRunner
  /** Model review sends workbook content to Claude: asked once per session for workbooks not started here. */
  readonly reviewConsent: ReviewConsent
  readonly transport: AiTransport
  private readonly tools: () => ToolContext
  private sidebar: IDisposable | null = null
  private waiting = new Map<string, (decision: Decision) => void>()
  private previews = new Map<string, IDisposable[]>()
  private statusListeners = new Set<() => void>()
  private status: AiStatus | 'loading' | 'error' | 'offline' = 'loading'
  focusInput: (() => void) | null = null
  /** Prefilled text for the input (quick actions). */
  draft = ''

  constructor(private readonly engine: { univer: Univer; univerAPI: FUniver }) {
    const api = engine.univerAPI
    const injector = engine.univer.__getInjector()
    const features = appFeatures(api, injector.get(ICommandService), () => this.reopen())
    this.transport = httpTransport()
    this.tools = () => ({ univerAPI: api, injector, features })
    this.session = new AssistantSession({
      transport: this.transport,
      tools: this.tools,
      context: () => this.context(),
      decide: (proposal) => this.awaitDecision(proposal),
    })
    this.task = new TaskRunner({
      transport: this.transport,
      tools: this.tools,
      context: () => this.context(),
      decide: (proposal) => this.awaitDecision(proposal),
      effort: () => this.session.getState().effort,
    })
    this.audit = new AuditRunner({
      transport: this.transport,
      tools: this.tools,
      context: () => this.context(),
      decide: (proposal) => this.awaitDecision(proposal),
      effort: () => this.session.getState().effort,
    })
    this.reviewConsent = new ReviewConsent((unitId, yes, no) => {
      showNotice({
        key: 'ai-review',
        message: `This workbook (${describeProvenance(provenanceOf(unitId))}) was not started here. Explaining or auditing it sends its formulas, values and labels to Claude and uses your API credits. Allow it for this session?`,
        enableLabel: 'Send to Claude',
        onEnable: () => {
          if (this.engine.univerAPI.getActiveWorkbook()?.getId() === unitId) yes()
        },
        onLater: no,
      })
    })
    void this.refreshStatus()
    // Back online (or just gone offline): check the connection again so the panel follows.
    onConnectivityChange(() => void this.refreshStatus())
  }

  // ---------------------------------------------------------------- status

  getStatus = (): AiStatus | 'loading' | 'error' | 'offline' => this.status

  subscribeStatus = (listener: () => void): (() => void) => {
    this.statusListeners.add(listener)
    return () => this.statusListeners.delete(listener)
  }

  async refreshStatus(): Promise<void> {
    try {
      this.status = await this.transport.status()
    } catch (error) {
      // Offline (src/app/offline.ts): the panel says so instead of showing the setup steps.
      this.status = isOfflineError(error) && error.reason === 'offline' ? 'offline' : 'error'
    }
    this.statusListeners.forEach((listener) => listener())
  }

  // ---------------------------------------------------------------- panel

  open(): void {
    if (!this.sidebar) {
      this.sidebar = this.engine.univerAPI.openSidebar({
        id: SIDEBAR_ID,
        header: { label: HEADER_COMPONENT_KEY },
        children: { label: PANEL_COMPONENT_KEY },
        width: 380,
        onClose: () => {
          this.sidebar = null
        },
      })
    }
    // The build and task forms focus their own boxes.
    if (!this.buildForm && !this.taskForm) setTimeout(() => this.focusInput?.(), 50)
  }

  /** Opens the panel again after another feature's panel took the sidebar (Univer shows one at a time). */
  reopen(): void {
    this.sidebar = null
    this.open()
  }

  toggle(): void {
    if (this.sidebar) this.close()
    else this.open()
  }

  close(): void {
    const sidebar = this.sidebar
    this.sidebar = null
    sidebar?.dispose()
  }

  // ---------------------------------------------------------------- guided actions

  /** What the tools act on: the live workbook, with the app's features. */
  toolContext(): ToolContext {
    return this.tools()
  }

  /** The active cell as `Sheet!A1`, or null without a workbook. */
  activeCell(): string | null {
    const workbook = this.engine.univerAPI.getActiveWorkbook()
    const sheet = workbook?.getActiveSheet()
    const range = workbook?.getActiveRange()
    if (!sheet || !range) return null
    const current = sheet.getSelection()?.getCurrentCell()
    const row = current?.actualRow ?? range.getRange().startRow
    const column = current?.actualColumn ?? range.getRange().startColumn
    return formatRange({ sheet: sheet.getSheetName(), startRow: row, endRow: row, startColumn: column, endColumn: column })
  }

  /** The selection as `Sheet!A1:C9`, or null. */
  activeRange(): string | null {
    const workbook = this.engine.univerAPI.getActiveWorkbook()
    const range = workbook?.getActiveRange()
    if (!workbook || !range) return null
    return formatRange({ sheet: workbook.getActiveSheet().getSheetName(), ...range.getRange() })
  }

  /** Whether a guided action can start now (not while Claude is answering or a task runs). */
  canStart(): boolean {
    return !this.session.busy && !this.task.busy && !this.audit.busy
  }

  private notify(text: string): void {
    this.engine.univerAPI.showMessage({ content: text, type: 'warning' as never, duration: 5000 })
  }

  private start(action: ActionId, text: string, options: SendOptions = {}): void {
    this.open()
    if (this.task.busy || this.audit.busy) {
      this.notify(this.audit.busy ? 'An audit is running; stop it first.' : 'A task is running; stop it first.')
      return
    }
    if (this.task.active) this.task.reset()
    if (this.audit.active) this.audit.reset()
    if (this.session.busy) {
      this.notify('Claude is still answering; press Stop or wait, then try again.')
      return
    }
    for (const [id, resolve] of this.waiting) {
      resolve({ approved: [] })
      this.clearPreview(id)
    }
    this.waiting.clear()
    void this.session.startAction(action, text, options)
  }

  // The panel's "Build a model" form, opened from the ribbon, the palette or the context menu.
  private buildForm = false
  private uiListeners = new Set<() => void>()
  subscribeUi = (listener: () => void): (() => void) => {
    this.uiListeners.add(listener)
    return () => this.uiListeners.delete(listener)
  }
  getBuildForm = (): boolean => this.buildForm

  setBuildForm(open: boolean): void {
    this.buildForm = open
    if (open) this.taskForm = false
    if (open) this.open()
    this.uiListeners.forEach((listener) => listener())
  }

  // The panel's "Run a task…" form.
  private taskForm = false
  getTaskForm = (): boolean => this.taskForm

  setTaskForm(open: boolean): void {
    this.taskForm = open
    if (open) this.buildForm = false
    if (open) this.open()
    this.uiListeners.forEach((listener) => listener())
  }

  /** "Run a task…": Claude plans the described job; nothing runs until the user approves the plan. */
  startTask(description: string, options: { limits?: Partial<Limits>; mode?: ApprovalMode } = {}): void {
    const text = description.trim()
    if (!text) return
    if (this.session.busy || this.task.busy || this.audit.busy) {
      this.notify('Claude is still answering; press Stop or wait, then try again.')
      return
    }
    if (this.audit.active) this.audit.reset()
    this.setTaskForm(false)
    this.open()
    void this.task.plan(text, options)
  }

  /** Stops the task; a proposal waiting for approval is dropped (nothing of it is applied). */
  stopTask(): void {
    this.task.stop()
    for (const [id, resolve] of this.waiting) {
      resolve({ approved: [] })
      this.clearPreview(id)
    }
    this.waiting.clear()
  }

  /** Leaves task mode (the task's applied steps stay). */
  endTask(): void {
    if (this.task.busy) return
    for (const [id, resolve] of this.waiting) {
      resolve({ approved: [] })
      this.clearPreview(id)
    }
    this.waiting.clear()
    this.task.reset()
  }

  /** Opens the panel with `text` in its box, for the user to edit and send (nothing is sent). */
  prefill(text: string): void {
    this.draft = text
    this.open()
    this.uiListeners.forEach((listener) => listener())
    setTimeout(() => this.focusInput?.(), 60)
  }

  /** "Analyse with AI" on a block of data: the question is prefilled with the range. */
  analyseRange(range: string | null = this.activeRange()): void {
    if (!range) return
    this.prefill(`Analyse the data in ${range}: summarise what it contains, the main patterns, trends and outliers, and suggest a chart or pivot that would show them.`)
  }

  /** "Build a model…": the user's description starts a build conversation. */
  buildModel(description: string): void {
    const text = description.trim()
    if (!text) return
    this.setBuildForm(false)
    this.start('build-model', `Build this model: ${text}`, { display: `Build a model: ${text}` })
  }

  /** "Explain this workbook / range". */
  explain(range: string | null = null): void {
    this.start('explain', range ? `Explain how ${range} works: its inputs, calculations and outputs.` : 'Explain how this workbook works: its inputs, calculations and outputs.', { display: range ? `Explain ${range}` : 'Explain this workbook' })
  }

  /** "Fix this error with AI" on a cell (the active one by default): the context is gathered here first. */
  async fixError(ref: string | null = this.activeCell()): Promise<void> {
    if (!ref) return
    let context: Awaited<ReturnType<typeof gatherErrorContext>>
    try {
      context = await gatherErrorContext(this.tools(), ref)
    } catch (error) {
      this.notify(error instanceof Error ? error.message : String(error))
      return
    }
    const what = context.problem === 'circular' ? 'circular reference' : `${context.problem} error`
    this.start('fix-error', `Fix the ${what} in ${context.cell}.`, { attachments: [context.block], display: `Fix the ${what} in ${context.cell}` })
  }

  // ---------------------------------------------------------------- model review

  /** The active cell as a graph cell, or null. */
  private activeGraphCell(): { sheetId: string; row: number; column: number } | null {
    const workbook = this.engine.univerAPI.getActiveWorkbook()
    const sheet = workbook?.getActiveSheet()
    const range = workbook?.getActiveRange()
    if (!sheet || !range) return null
    const current = sheet.getSelection()?.getCurrentCell()
    return { sheetId: sheet.getSheetId(), row: current?.actualRow ?? range.getRange().startRow, column: current?.actualColumn ?? range.getRange().startColumn }
  }

  /**
   * "Explain this number": the active cell's precedent chain (src/ai/review/payload.ts) goes to
   * Claude as untrusted data; the reply walks through it with each cell a link. Asks first for a
   * workbook not started here.
   */
  explainNumber(cell = this.activeGraphCell()): void {
    const unitId = this.engine.univerAPI.getActiveWorkbook()?.getId()
    if (!cell || !unitId) return
    if (!this.canStart()) {
      this.open()
      this.notify('Claude is still answering; press Stop or wait, then try again.')
      return
    }
    if (!this.reviewConsent.run(unitId, () => void this.runExplain(cell))) {
      this.notify('Explaining sends this workbook\'s content to Claude: choose "Send to Claude" in the bar above to go on.')
    }
  }

  private async runExplain(cell: { sheetId: string; row: number; column: number }): Promise<void> {
    hideNotice('ai-review')
    let built: Awaited<ReturnType<typeof buildExplainPayload>>
    try {
      built = await buildExplainPayload(this.tools(), cell)
    } catch (error) {
      this.notify(error instanceof Error ? error.message : String(error))
      return
    }
    const workbook = this.engine.univerAPI.getActiveWorkbook()
    const sheetName = workbook?.getSheetBySheetId(cell.sheetId)?.getSheetName() ?? null
    conversationRefs.clear()
    rememberRefs(workbook?.getId() ?? '', sheetName, built.refs)
    const target = built.payload.target
    this.start('explain-number', `Explain how the number in ${target} is worked out, in plain English.`, { attachments: [framePayload(built.json)], display: `Explain this number: ${target}` })
  }

  /**
   * "Draft commentary with AI" on a variance block: the app gathered the lines (an untrusted,
   * framed payload, src/finance/variance/commentary.ts); Claude proposes write_range calls into
   * the commentary cells, applied only when the user approves. Asks first for a workbook not started here.
   */
  draftVarianceCommentary(request: { payload: string; display: string }): void {
    const unitId = this.engine.univerAPI.getActiveWorkbook()?.getId()
    if (!unitId || !request.payload) return
    this.open()
    if (!this.canStart()) {
      this.notify('Claude is still answering; press Stop or wait, then try again.')
      return
    }
    if (!this.reviewConsent.run(unitId, () => {
      hideNotice('ai-review')
      this.start('variance-commentary', 'Draft a one-line commentary for each of the largest variances in this variance analysis.', { attachments: [request.payload], display: request.display })
    })) {
      this.notify('Drafting commentary sends these lines to Claude: choose "Send to Claude" in the bar above to go on.')
    }
  }

  /** "Audit this model": an AI task with read-only checks and fixes as proposals. Asks first for a workbook not started here. */
  startAudit(options: { limits?: Partial<Limits> } = {}): void {
    const unitId = this.engine.univerAPI.getActiveWorkbook()?.getId()
    if (!unitId) return
    this.open()
    if (!this.canStart()) {
      this.notify('Claude is still answering; press Stop or wait, then try again.')
      return
    }
    if (!this.reviewConsent.run(unitId, () => {
      hideNotice('ai-review')
      this.setTaskForm(false)
      this.setBuildForm(false)
      if (this.task.active) this.task.reset()
      this.session.reset()
      this.open()
      void this.audit.start(options)
    })) {
      this.notify('Auditing sends this workbook\'s content to Claude: choose "Send to Claude" in the bar above to go on.')
    }
  }

  /** Stops the audit; a waiting fix is not applied. */
  stopAudit(): void {
    this.audit.stop()
    for (const [id, resolve] of this.waiting) {
      resolve({ approved: [] })
      this.clearPreview(id)
    }
    this.waiting.clear()
  }

  endAudit(): void {
    if (this.audit.busy) return
    this.audit.reset()
    conversationRefs.clear()
  }

  /** The audit report as a notebook page (one undo step). Returns the notebook's title, or null. */
  exportAuditToNotebook(): string | null {
    const report = this.audit.getState().report
    const workbook = this.engine.univerAPI.getActiveWorkbook()
    if (!report || !workbook) return null
    const notebook = auditNotebook(report)
    const unitId = workbook.getId()
    const injector = this.engine.univer.__getInjector()
    const params: SetNotebookParams = { unitId, key: notebook.id, notebook }
    const commands = injector.get(ICommandService)
    let ok = false
    try {
      ok = commands.syncExecuteCommand(SET_NOTEBOOK_MUTATION, params)
    } catch {
      ok = false
    }
    if (!ok) {
      this.notify('Notebooks are not available here.')
      return null
    }
    const undo = injector.get(IUndoRedoService)
    undo.pushUndoRedo({ unitID: unitId, undoMutations: [{ id: SET_NOTEBOOK_MUTATION, params: { unitId, key: notebook.id, notebook: null } satisfies SetNotebookParams }], redoMutations: [{ id: SET_NOTEBOOK_MUTATION, params }] })
    nameUndoEntry(undo.pitchTopUndoElement() as object | null, 'Audit report to notebook')
    this.engine.univerAPI.showMessage({ content: `Added the notebook "${notebook.title}" (View › Notebook).`, type: 'success' as never, duration: 4000 })
    return notebook.title
  }

  /** A cell link in a reply: shows the cell (or range) and flashes it. */
  revealRef(target: LinkTarget): void {
    this.reveal(target)
    const sheet = this.engine.univerAPI.getActiveWorkbook()?.getSheetBySheetId(target.sheetId)
    if (!sheet) return
    try {
      const model = sheet.getSheet()
      const rows = Math.min(target.endRow, model.getRowCount() - 1) - target.startRow + 1
      const columns = Math.min(target.endColumn, model.getColumnCount() - 1) - target.startColumn + 1
      if (rows < 1 || columns < 1) return
      const flash = sheet.getRange(target.startRow, target.startColumn, rows, columns).highlight({ stroke: '#2563eb', fill: 'rgba(37, 99, 235, 0.15)', strokeWidth: 2, widgets: {} })
      setTimeout(() => flash.dispose(), 1200)
    } catch {
      // A sheet that is not drawn yet goes without the flash.
    }
  }

  /** "Insert as a note sheet" for an explanation; returns the new sheet's name. */
  async insertNotes(markdown: string): Promise<string | null> {
    try {
      const name = await insertNoteSheet(this.tools(), markdown)
      const workbook = this.engine.univerAPI.getActiveWorkbook()
      const sheet = workbook?.getSheetByName(name)
      if (workbook && sheet) workbook.setActiveSheet(sheet)
      this.engine.univerAPI.showMessage({ content: `Added the sheet "${name}".`, type: 'success' as never, duration: 3000 })
      return name
    } catch (error) {
      this.notify(error instanceof Error ? error.message : String(error))
      return null
    }
  }

  /** Another workbook was opened or a new one started: the conversation belonged to the old one. */
  newConversation(): void {
    for (const [id, resolve] of this.waiting) {
      resolve({ approved: [] })
      this.clearPreview(id)
    }
    this.waiting.clear()
    this.session.reset()
    this.task.reset()
    this.audit.reset()
    conversationRefs.clear()
    hideNotice('ai-review')
  }

  // ---------------------------------------------------------------- context

  private context(): WorkbookContext | null {
    const workbook = this.engine.univerAPI.getActiveWorkbook()
    if (!workbook) return null
    const sheet = workbook.getActiveSheet()
    const selection = workbook.getActiveRange()
    const used = usedRange(this.engine.univerAPI, sheet)
    return {
      activeSheet: sheet.getSheetName(),
      selection: selection ? formatRange({ sheet: null, ...selection.getRange() }) : null,
      usedRange: used ? formatRange({ sheet: null, ...used }) : null,
      sheets: workbook.getSheets().map((s) => s.getSheetName()),
    }
  }

  // ---------------------------------------------------------------- proposals

  private awaitDecision(proposal: Proposal): Promise<Decision> {
    this.showPreview(proposal)
    this.open()
    return new Promise((resolve) => {
      this.waiting.set(proposal.id, (decision) => {
        this.clearPreview(proposal.id)
        resolve(decision)
      })
    })
  }

  /** Called by the proposal card. Only a user's click reaches this. */
  decide(proposalId: string, decision: Decision): void {
    const resolve = this.waiting.get(proposalId)
    this.waiting.delete(proposalId)
    resolve?.(decision)
  }

  /** Outlines every target range on the sheet in view and moves to the first one. */
  private showPreview(proposal: Proposal): void {
    const targets = proposal.changes.flatMap((c) => c.targets)
    if (targets.length) this.reveal(targets[0])
    this.redrawPreview(proposal)
  }

  redrawPreview(proposal: Proposal): void {
    this.clearPreview(proposal.id)
    const workbook = this.engine.univerAPI.getActiveWorkbook()
    const sheet = workbook?.getActiveSheet()
    if (!sheet) return
    const handles: IDisposable[] = []
    for (const target of proposal.changes.flatMap((c) => c.targets)) {
      if (target.sheetId !== sheet.getSheetId()) continue
      const model = sheet.getSheet()
      const rows = Math.min(target.endRow, model.getRowCount() - 1) - target.startRow + 1
      const columns = Math.min(target.endColumn, model.getColumnCount() - 1) - target.startColumn + 1
      if (rows < 1 || columns < 1) continue
      try {
        handles.push(sheet.getRange(target.startRow, target.startColumn, rows, columns).highlight({
          stroke: '#d97706',
          fill: 'rgba(217, 119, 6, 0.08)',
          strokeWidth: 2,
          widgets: {},
        }))
      } catch {
        // A sheet that is not drawn yet goes without the outline.
      }
    }
    this.previews.set(proposal.id, handles)
  }

  private clearPreview(proposalId: string): void {
    this.previews.get(proposalId)?.forEach((handle) => handle.dispose())
    this.previews.delete(proposalId)
  }

  /** Shows a range: switches to its sheet and selects it. */
  reveal(target: SheetRange): void {
    const workbook = this.engine.univerAPI.getActiveWorkbook()
    const sheet = workbook?.getSheetBySheetId(target.sheetId)
    if (!workbook || !sheet) return
    workbook.setActiveSheet(sheet)
    const model = sheet.getSheet()
    const rows = Math.min(target.endRow, model.getRowCount() - 1) - target.startRow + 1
    const columns = Math.min(target.endColumn, model.getColumnCount() - 1) - target.startColumn + 1
    if (rows > 0 && columns > 0) sheet.getRange(target.startRow, target.startColumn, rows, columns).activate()
  }

  dispose(): void {
    this.newConversation()
    this.close()
    setAssistant(null)
  }
}

export function startAssistant(engine: { univer: Univer; univerAPI: FUniver }): AssistantController {
  const controller = new AssistantController(engine)
  const component = engine.univerAPI.registerComponent(PANEL_COMPONENT_KEY, AssistantPanel)
  // The sidebar's title row (the mark, "Assistant", New conversation), drawn inside Univer's own header.
  const header = engine.univerAPI.registerComponent(HEADER_COMPONENT_KEY, AssistantHeader)
  setAssistant(controller)
  if (import.meta.env.DEV) (window as unknown as { __ai?: unknown }).__ai = controller
  const dispose = controller.dispose.bind(controller)
  controller.dispose = () => {
    dispose()
    component.dispose()
    header.dispose()
    if (import.meta.env.DEV) delete (window as unknown as { __ai?: unknown }).__ai
  }
  return controller
}
