/**
 * The assistant's lazily loaded part: the session, the side panel, and the grid
 * preview of proposed changes. `index.ts` imports this the first time the panel is
 * opened, so none of it is in the initial bundle.
 */
import type { FUniver, IDisposable, Univer } from '@univerjs/presets'
import { ICommandService } from '@univerjs/presets'
import { formatRange } from './a1'
import { setAssistant } from './current'
import { appFeatures } from './glue'
import { AssistantSession, type Decision, type Proposal } from './loop'
import type { WorkbookContext } from './request'
import type { SheetRange } from './tools/features'
import { usedRange } from './tools/workbook'
import { type AiStatus, type AiTransport, httpTransport } from './transport'
import { AssistantPanel } from './ui/Panel'

export const PANEL_COMPONENT_KEY = 'ai-assistant-panel'
const SIDEBAR_ID = 'ai-assistant-sidebar'

export class AssistantController {
  readonly session: AssistantSession
  readonly transport: AiTransport
  private sidebar: IDisposable | null = null
  private waiting = new Map<string, (decision: Decision) => void>()
  private previews = new Map<string, IDisposable[]>()
  private statusListeners = new Set<() => void>()
  private status: AiStatus | 'loading' | 'error' = 'loading'
  focusInput: (() => void) | null = null
  /** Prefilled text for the input (quick actions). */
  draft = ''

  constructor(private readonly engine: { univer: Univer; univerAPI: FUniver }) {
    const api = engine.univerAPI
    const injector = engine.univer.__getInjector()
    const features = appFeatures(api, injector.get(ICommandService), () => this.reopen())
    this.transport = httpTransport()
    this.session = new AssistantSession({
      transport: this.transport,
      tools: () => ({ univerAPI: api, injector, features }),
      context: () => this.context(),
      decide: (proposal) => this.awaitDecision(proposal),
    })
    void this.refreshStatus()
  }

  // ---------------------------------------------------------------- status

  getStatus = (): AiStatus | 'loading' | 'error' => this.status

  subscribeStatus = (listener: () => void): (() => void) => {
    this.statusListeners.add(listener)
    return () => this.statusListeners.delete(listener)
  }

  async refreshStatus(): Promise<void> {
    try {
      this.status = await this.transport.status()
    } catch {
      this.status = 'error'
    }
    this.statusListeners.forEach((listener) => listener())
  }

  // ---------------------------------------------------------------- panel

  open(): void {
    if (!this.sidebar) {
      this.sidebar = this.engine.univerAPI.openSidebar({
        id: SIDEBAR_ID,
        header: { title: 'Assistant' },
        children: { label: PANEL_COMPONENT_KEY },
        width: 380,
        onClose: () => {
          this.sidebar = null
        },
      })
    }
    setTimeout(() => this.focusInput?.(), 50)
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

  /** Another workbook was opened or a new one started: the conversation belonged to the old one. */
  newConversation(): void {
    for (const [id, resolve] of this.waiting) {
      resolve({ approved: [] })
      this.clearPreview(id)
    }
    this.waiting.clear()
    this.session.reset()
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
  setAssistant(controller)
  if (import.meta.env.DEV) (window as unknown as { __ai?: unknown }).__ai = controller
  const dispose = controller.dispose.bind(controller)
  controller.dispose = () => {
    dispose()
    component.dispose()
    if (import.meta.env.DEV) delete (window as unknown as { __ai?: unknown }).__ai
  }
  return controller
}
