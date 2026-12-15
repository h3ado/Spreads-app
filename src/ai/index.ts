import { IconManager, IMenuManagerService, IShortcutService, IUIPartsService, KeyCode, MenuItemType, MetaKeys, SheetsUIPart } from '@univerjs/preset-sheets-core'
import type { FUniver, IDisposable, Injector, Univer } from '@univerjs/presets'
import { CommandType, ICommandService, IConfigService } from '@univerjs/presets'
import { createElement } from 'react'
import { Observable } from 'rxjs'
import { getUiSettings, onUiSettings } from '../app/ui-settings'
import { circularCells } from '../audit/model-check'
import { OPEN_FORMULA_BOX_EVENT } from './current'
import { attachAiFormulaWorker, setLocalAiHost } from './formula'
import { FormulaHost } from './formula-policy'

export { aiAllowedWithoutAsking, containsAiFormula } from './consent'
import { readCell, spillsOf } from './tools/workbook'
import { createFormulaAux } from './ui/FormulaAux'
import { describeProvenance, provenanceOf } from '../security/provenance'
import { aiAllowedWithoutAsking, containsAiFormula } from './consent'
import { hideNotice, showNotice } from '../security/notice'

const ERROR_VALUE = /^#(?:N\/A|NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|SPILL!|CALC!)$/i

/** Whether the active cell shows an error or is part of a circular reference (for the context menu). */
function activeCellHasError(univerAPI: FUniver, injector: Injector): boolean {
  try {
    const workbook = univerAPI.getActiveWorkbook()
    const sheet = workbook?.getActiveSheet()
    const range = workbook?.getActiveRange()?.getRange()
    if (!workbook || !sheet || !range) return false
    const current = sheet.getSelection()?.getCurrentCell()
    const row = current?.actualRow ?? range.startRow
    const column = current?.actualColumn ?? range.startColumn
    const cell = readCell(sheet, row, column, spillsOf(univerAPI, sheet))
    if (typeof cell.value === 'string' && ERROR_VALUE.test(cell.value.trim())) return true
    if (!cell.formula) return false
    return circularCells(injector, workbook.getId()).some((c) => c.sheetId === sheet.getSheetId() && c.row === row && c.column === column)
  } catch {
    return false
  }
}

type Controller = import('./runtime').AssistantController

const ICON_KEY = 'ai-assistant-icon'
const TOGGLE_COMMAND = 'ai-assistant.toggle'
export const EXPLAIN_NUMBER_COMMAND = 'ai-assistant.explain-number'
export const AUDIT_MODEL_COMMAND = 'ai-assistant.audit-model'
/** Run by Finance › Draft Commentary (src/finance/variance) with `{ payload, display }`: the framed lines of a variance block. */
export const VARIANCE_COMMENTARY_COMMAND = 'ai-assistant.variance-commentary'
const OPEN_COMMAND = 'ai-assistant.open'
/** How long a credentials check is trusted before =AI() asks the server again. */
const STATUS_TTL_MS = 30_000

function AssistantIcon() {
  return createElement(
    'svg',
    { viewBox: '0 0 16 16', width: '1em', height: '1em', 'aria-hidden': true, fill: 'none', stroke: 'currentColor', strokeWidth: 1.2, strokeLinejoin: 'round' },
    createElement('path', { d: 'M2.5 3.5h11v7h-6l-3 2.5v-2.5h-2z' }),
    createElement('path', { d: 'M8 5.2l.6 1.4 1.4.6-1.4.6L8 9.2l-.6-1.4-1.4-.6 1.4-.6z', fill: 'currentColor', stroke: 'none' }),
  )
}

const EXPLAIN_ICON_KEY = 'ai-explain-number-icon'
const AUDIT_ICON_KEY = 'ai-audit-model-icon'

/** A magnifier over "123": explain how a number is worked out. */
function ExplainNumberIcon() {
  return createElement(
    'svg',
    { viewBox: '0 0 16 16', width: '1em', height: '1em', 'aria-hidden': true, fill: 'none', stroke: 'currentColor', strokeWidth: 1.2, strokeLinecap: 'round', strokeLinejoin: 'round' },
    createElement('circle', { cx: 6.5, cy: 6.5, r: 4.5 }),
    createElement('path', { d: 'M10 10l4.5 4.5' }),
    createElement('path', { d: 'M4.5 5.2l1-.7v4M7 5h1.6l-1.4 1.6h.6a.9.9 0 0 1 0 1.8H7', strokeWidth: 1 }),
  )
}

/** A clipboard with a tick and a spark: Claude reviews the model. */
function AuditModelIcon() {
  return createElement(
    'svg',
    { viewBox: '0 0 16 16', width: '1em', height: '1em', 'aria-hidden': true, fill: 'none', stroke: 'currentColor', strokeWidth: 1.2, strokeLinecap: 'round', strokeLinejoin: 'round' },
    createElement('path', { d: 'M5 2.5H3.5v12h9v-12H11' }),
    createElement('path', { d: 'M5.5 1.5h5v2h-5z' }),
    createElement('path', { d: 'M5.5 9l1.7 1.7L10.5 7' }),
    createElement('path', { d: 'M12.5 11.2l.4.9.9.4-.9.4-.4.9-.4-.9-.9-.4.9-.4z', fill: 'currentColor', stroke: 'none' }),
  )
}

/**
 * AI assistant: a Claude side panel that reads and edits the workbook with the
 * user's approval, plus the =AI() cell function's UI-thread side.
 * Called once on the UI thread after the grid starts. Workbooks are replaced when the
 * user opens a file or starts a new one, so anything installed here must follow the
 * active workbook rather than capture it.
 *
 * Eager here: the ribbon entry, Cmd/Ctrl+K, and the =AI() host (formulas calculate
 * without the panel open). The panel, the agent loop and the SDK's stream reader are
 * a separate chunk (`runtime.ts`), loaded the first time the panel opens.
 *
 * @returns a function that removes everything this installed.
 */
export function installAi(engine: { univer: Univer; univerAPI: FUniver }): () => void {
  const { univerAPI } = engine
  const injector = engine.univer.__getInjector()
  const disposables: IDisposable[] = []
  let disposed = false
  let controller: Controller | null = null
  let loading: Promise<Controller | null> | null = null

  const load = (): Promise<Controller | null> => {
    loading ??= import('./runtime').then((runtime) => {
      // The grid may have been torn down while the chunk was downloading.
      if (!disposed) controller = runtime.startAssistant(engine)
      return controller
    })
    return loading
  }
  const toggle = () => void load().then((c) => c?.toggle())

  // ---- ribbon: Start tab, and Cmd/Ctrl+K
  // Customise → "AI assistant buttons" hides the Start tab's two buttons (Cmd/Ctrl+K and the palette still work).
  const ribbonHidden$ = () => new Observable<boolean>((subscriber) => {
    subscriber.next(!getUiSettings().aiButton)
    return onUiSettings((next) => subscriber.next(!next.aiButton))
  })
  disposables.push(injector.get(IconManager).register(ICON_KEY, AssistantIcon))
  disposables.push(injector.get(IconManager).register(EXPLAIN_ICON_KEY, ExplainNumberIcon))
  disposables.push(injector.get(IconManager).register(AUDIT_ICON_KEY, AuditModelIcon))
  disposables.push(injector.get(ICommandService).registerCommand({
    id: TOGGLE_COMMAND,
    type: CommandType.COMMAND,
    handler: () => {
      toggle()
      return true
    },
  }))
  // Its own group at the front of the Start tab: the tab's later groups spill into the overflow
  // menu at normal window widths, and the assistant should always be in view.
  injector.get(IMenuManagerService).mergeMenu({
    'ribbon.start': {
      'ribbon.start.assistant': {
        order: -1,
        [TOGGLE_COMMAND]: {
          order: 0,
          menuItemFactory: () => ({ id: TOGGLE_COMMAND, type: MenuItemType.BUTTON, icon: ICON_KEY, title: 'Assistant', tooltip: 'Ask Claude about this workbook (Cmd/Ctrl+K)', hidden$: ribbonHidden$() }),
        },
      },
    },
  })
  // Univer binds Cmd/Ctrl+K to Insert Link; the assistant takes the key (links stay on the ribbon and the
  // context menu). Inside the grid Univer's shortcut service sees the key first, so the assistant registers
  // the same binding there with a higher priority; elsewhere (the panel, the formula bar) a window listener
  // in the capture phase catches it. Both only open the panel, so it does not matter if both run.
  disposables.push(injector.get(ICommandService).registerCommand({
    id: OPEN_COMMAND,
    type: CommandType.COMMAND,
    handler: () => {
      void load().then((c) => c?.open())
      return true
    },
  }))
  disposables.push(injector.get(IShortcutService).registerShortcut({
    id: OPEN_COMMAND,
    binding: KeyCode.K | MetaKeys.CTRL_COMMAND,
    priority: 1000,
    preconditions: () => true,
  }))
  // ---- guided actions: ribbon dropdown (also listed in the command palette), cell context menu, fx ✨ box
  const actions: Array<{ id: string; title: string; tooltip: string; run: (c: Controller) => unknown }> = [
    { id: 'ai-assistant.build-model', title: 'Build a model…', tooltip: 'Describe a model; Claude plans it and proposes the whole build for your approval', run: (c) => c.setBuildForm(true) },
    { id: 'ai-assistant.explain-workbook', title: 'Explain this workbook', tooltip: 'A walkthrough of the inputs, calculations and outputs', run: (c) => c.explain() },
    { id: 'ai-assistant.explain-range', title: 'Explain this range', tooltip: 'Explain how the selected cells are calculated', run: (c) => c.explain(c.activeRange()) },
    { id: 'ai-assistant.fix-error', title: 'Fix this error with AI', tooltip: 'Propose a fix for the error in the active cell, with a preview of the new values', run: (c) => c.fixError() },
    { id: 'ai-assistant.analyse-range', title: 'Analyse this data', tooltip: 'Open the assistant with a question about the selected cells, ready to send', run: (c) => c.analyseRange() },
    { id: 'ai-assistant.run-task', title: 'Run a task…', tooltip: 'Describe a multi-step job; Claude proposes a plan for your approval, then runs it step by step with self-checks', run: (c) => c.setTaskForm(true) },
    // Model review (src/ai/review): the active cell's precedent chain explained in plain English; an AI audit of the whole model.
    { id: EXPLAIN_NUMBER_COMMAND, title: 'Explain this number', tooltip: 'A plain-English walk-through of how the active cell\'s number is worked out, with each cell a link', run: (c) => c.explainNumber() },
    { id: AUDIT_MODEL_COMMAND, title: 'Audit this model', tooltip: 'Claude runs the app\'s checks over the whole model, prioritises what they find and proposes fixes for your approval', run: (c) => c.startAudit() },
  ]
  const commands = injector.get(ICommandService)
  for (const action of actions) {
    disposables.push(commands.registerCommand({
      id: action.id,
      type: CommandType.COMMAND,
      handler: () => {
        void load().then((c) => c && action.run(c))
        return true
      },
    }))
  }
  disposables.push(commands.registerCommand({
    id: VARIANCE_COMMENTARY_COMMAND,
    type: CommandType.COMMAND,
    handler: (_accessor, params?: { payload?: unknown; display?: unknown }) => {
      const payload = typeof params?.payload === 'string' ? params.payload : ''
      const display = typeof params?.display === 'string' ? params.display.slice(0, 200) : 'Draft variance commentary'
      if (!payload) return false
      void load().then((c) => c?.draftVarianceCommentary({ payload, display }))
      return true
    },
  }))
  const FORMULA_COMMAND = 'ai-assistant.formula-from-description'
  disposables.push(commands.registerCommand({
    id: FORMULA_COMMAND,
    type: CommandType.COMMAND,
    handler: () => {
      window.dispatchEvent(new CustomEvent(OPEN_FORMULA_BOX_EVENT))
      return true
    },
  }))
  const item = (id: string, title: string, tooltip: string, order: number, extra: Record<string, unknown> = {}) => ({
    [id]: { order, menuItemFactory: () => ({ id, type: MenuItemType.BUTTON, title, tooltip, ...extra }) },
  })
  const entries = (order: number) => ({
    ...item(actions[0].id, actions[0].title, actions[0].tooltip, order),
    ...item(actions[1].id, actions[1].title, actions[1].tooltip, order + 1),
    ...item(actions[2].id, actions[2].title, actions[2].tooltip, order + 2),
    ...item(actions[3].id, 'Fix error in active cell', actions[3].tooltip, order + 3),
    ...item(FORMULA_COMMAND, 'Formula from a description…', 'Write a formula for the active cell from a description (fx ✨ by the formula bar)', order + 4),
    ...item(actions[4].id, actions[4].title, actions[4].tooltip, order + 5),
    ...item(actions[5].id, actions[5].title, actions[5].tooltip, order + 6),
    ...item(actions[6].id, actions[6].title, actions[6].tooltip, order + 7),
    ...item(actions[7].id, actions[7].title, actions[7].tooltip, order + 8),
  })
  /** Shown only on a cell that shows an error or sits in a circular reference. */
  const noError$ = new Observable<boolean>((subscriber) => {
    subscriber.next(!activeCellHasError(univerAPI, injector))
  })
  injector.get(IMenuManagerService).mergeMenu({
    'ribbon.start': {
      'ribbon.start.assistant': {
        'ai-assistant.actions': {
          order: 1,
          menuItemFactory: () => ({ id: 'ai-assistant.actions', type: MenuItemType.SUBITEMS, icon: ICON_KEY, title: 'AI actions', tooltip: 'Build a model, run a task, explain, fix an error, write a formula', hidden$: ribbonHidden$() }),
          ...entries(0),
        },
      },
    },
    'contextMenu.mainArea': {
      'contextMenu.others': {
        ...item(actions[3].id, actions[3].title, actions[3].tooltip, 0, { hidden$: noError$, icon: ICON_KEY }),
        'ai-assistant.context': {
          order: 30,
          menuItemFactory: () => ({ id: 'ai-assistant.context', type: MenuItemType.SUBITEMS, title: 'Ask AI', icon: ICON_KEY }),
          ...item(actions[6].id, actions[6].title, actions[6].tooltip, 0),
          ...item(actions[2].id, 'Explain this range', actions[2].tooltip, 1),
          ...item(FORMULA_COMMAND, 'Formula from a description…', 'Write a formula for the active cell from a description', 2),
          ...item(actions[0].id, actions[0].title, actions[0].tooltip, 3),
        },
      },
    },
    // Formulas tab: an "AI Review" group after Formula Auditing (src/univer/ribbon-layout.ts lays it out).
    'ribbon.formulas': {
      'ribbon.formulas.ai': {
        order: 3,
        title: 'AI Review',
        ...item(EXPLAIN_NUMBER_COMMAND, 'Explain Number', actions[6].tooltip, 0, { icon: EXPLAIN_ICON_KEY, hidden$: ribbonHidden$() }),
        ...item(AUDIT_MODEL_COMMAND, 'Audit Model', actions[7].tooltip, 1, { icon: AUDIT_ICON_KEY, hidden$: ribbonHidden$() }),
      },
    },
  })
  const FormulaAux = createFormulaAux(load)
  disposables.push(injector.get(IUIPartsService).registerComponent(SheetsUIPart.FORMULA_AUX, () => FormulaAux))

  const onKeyDown = (event: KeyboardEvent) => {
    if (!(event.metaKey || event.ctrlKey) || event.altKey || event.shiftKey || event.key.toLowerCase() !== 'k') return
    event.preventDefault()
    event.stopPropagation()
    void load().then((c) => c?.open())
  }
  window.addEventListener('keydown', onKeyDown, true)
  disposables.push({ dispose: () => window.removeEventListener('keydown', onKeyDown, true) })

  // ---- =AI(): the rules and the calls live on this thread
  let status: { at: number; configured: Promise<boolean> } | null = null
  const hasCredentials = () => {
    if (!status || Date.now() - status.at > STATUS_TTL_MS) {
      status = {
        at: Date.now(),
        configured: fetch('/api/ai/status', { credentials: 'same-origin', cache: 'no-store' })
          .then((response) => (response.ok ? response.json() as Promise<{ configured?: boolean }> : null))
          .then((body) => body?.configured === true, () => false),
      }
    }
    return status.configured
  }
  /** Per workbook: may its =AI() formulas call Claude? Unknown workbooks may not. */
  const allowed = new Map<string, boolean>()
  /** Workbooks whose "Not now" the user chose: asked again only after a restart. */
  const declined = new Set<string>()
  let recalcTimer = 0
  const recalculate = () => {
    clearTimeout(recalcTimer)
    // Answers arrive one by one; one recalculation shows a burst of them.
    recalcTimer = window.setTimeout(() => univerAPI.getFormula().executeCalculation(), 250)
  }
  disposables.push({ dispose: () => clearTimeout(recalcTimer) })

  const hideConsent = () => hideNotice('ai')
  let bridge: { clearBlocked(): void; dispose(): void } | null = null
  const enable = (unitId: string) => {
    allowed.set(unitId, true)
    hideConsent()
    bridge?.clearBlocked()
    recalculate()
  }
  const showConsent = (unitId: string) => {
    if (declined.has(unitId) || univerAPI.getActiveWorkbook()?.getId() !== unitId) return
    showNotice({
      key: 'ai',
      message: `This workbook (${describeProvenance(provenanceOf(unitId))}) uses =AI(). It sends cell values to Claude and uses your API credits, so it stays off (#N/A) until you enable it.`,
      enableLabel: 'Enable AI formulas',
      onEnable: () => enable(unitId),
      onLater: () => declined.add(unitId),
    })
  }
  disposables.push({ dispose: hideConsent })

  const host = new FormulaHost({
    call: async (prompt, inputs) => (await import('./formula-call')).askClaude(prompt, inputs),
    hasCredentials,
    isEnabled: (unitId) => allowed.get(unitId) === true,
    onNeedsConsent: showConsent,
    onCapReached: () => univerAPI.showMessage({ content: `=AI() reached its limit of ${host.cap} calls for this session and now returns #N/A.`, type: 'warning' as never, duration: 8000 }),
  })
  const handle = (request: Parameters<FormulaHost['handle']>[0]) => host.handle(request)
  const worker = (injector.get(IConfigService).getConfig('rpc.main-thread.config') as { workerURL?: unknown } | undefined)?.workerURL
  if (typeof Worker !== 'undefined' && worker instanceof Worker) {
    bridge = attachAiFormulaWorker(worker, handle, recalculate)
    disposables.push({ dispose: () => bridge?.dispose() })
  } else {
    setLocalAiHost(handle, recalculate)
    disposables.push({ dispose: () => setLocalAiHost(null) })
  }

  // ---- a workbook was opened or started: new conversation, and =AI() consent for opened files
  disposables.push(univerAPI.addEvent(univerAPI.Event.WorkbookCreated, ({ workbook }) => {
    const unitId = workbook.getId()
    hideConsent()
    // Only a workbook started here may call Claude without asking; any other asks at its first =AI() call
    // (or now, when a cell already shows one), whatever its formulas look like.
    const trusted = aiAllowedWithoutAsking(unitId)
    allowed.set(unitId, trusted)
    if (!trusted && containsAiFormula(workbook.getWorkbook().getSnapshot() as never)) showConsent(unitId)
    controller?.newConversation()
  }))

  return () => {
    disposed = true
    controller?.dispose()
    controller = null
    disposables.forEach((d) => d.dispose())
  }
}
