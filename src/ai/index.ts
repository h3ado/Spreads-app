import { IconManager, IMenuManagerService, IShortcutService, KeyCode, MenuItemType, MetaKeys } from '@univerjs/preset-sheets-core'
import type { FUniver, IDisposable, Univer } from '@univerjs/presets'
import { CommandType, ICommandService, IConfigService } from '@univerjs/presets'
import { createElement } from 'react'
import { attachAiFormulaWorker, setLocalAiHost } from './formula'
import { FormulaHost } from './formula-policy'
import './consent.css'

type Controller = import('./runtime').AssistantController

const ICON_KEY = 'ai-assistant-icon'
const TOGGLE_COMMAND = 'ai-assistant.toggle'
const OPEN_COMMAND = 'ai-assistant.open'
/** How long a credentials check is trusted before =AI() asks the server again. */
const STATUS_TTL_MS = 30_000
/** A formula that calls AI(...), not a cell like AI1 or a name ending in AI. */
const AI_CALL = /(^|[^A-Za-z0-9_.$])AI\s*\(/i

function AssistantIcon() {
  return createElement(
    'svg',
    { viewBox: '0 0 16 16', width: '1em', height: '1em', 'aria-hidden': true, fill: 'none', stroke: 'currentColor', strokeWidth: 1.2, strokeLinejoin: 'round' },
    createElement('path', { d: 'M2.5 3.5h11v7h-6l-3 2.5v-2.5h-2z' }),
    createElement('path', { d: 'M8 5.2l.6 1.4 1.4.6-1.4.6L8 9.2l-.6-1.4-1.4-.6 1.4-.6z', fill: 'currentColor', stroke: 'none' }),
  )
}

/** Whether a workbook snapshot contains a formula that calls AI(). */
export function containsAiFormula(snapshot: { sheets?: Record<string, { cellData?: Record<string, Record<string, { f?: string | null } | null | undefined>> }> }): boolean {
  for (const sheet of Object.values(snapshot.sheets ?? {})) {
    for (const row of Object.values(sheet.cellData ?? {})) {
      for (const cell of Object.values(row ?? {})) if (cell?.f && AI_CALL.test(cell.f)) return true
    }
  }
  return false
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
  disposables.push(injector.get(IconManager).register(ICON_KEY, AssistantIcon))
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
          menuItemFactory: () => ({ id: TOGGLE_COMMAND, type: MenuItemType.BUTTON, icon: ICON_KEY, title: 'Assistant', tooltip: 'Ask Claude about this workbook (Cmd/Ctrl+K)' }),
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
  let consent: HTMLElement | null = null
  let recalcTimer = 0
  const recalculate = () => {
    clearTimeout(recalcTimer)
    // Answers arrive one by one; one recalculation shows a burst of them.
    recalcTimer = window.setTimeout(() => univerAPI.getFormula().executeCalculation(), 250)
  }
  disposables.push({ dispose: () => clearTimeout(recalcTimer) })

  const hideConsent = () => {
    consent?.remove()
    consent = null
  }
  let bridge: { clearBlocked(): void; dispose(): void } | null = null
  const enable = (unitId: string) => {
    allowed.set(unitId, true)
    hideConsent()
    bridge?.clearBlocked()
    recalculate()
  }
  const showConsent = (unitId: string) => {
    if (consent || univerAPI.getActiveWorkbook()?.getId() !== unitId) return
    consent = document.createElement('div')
    consent.className = 'ai-consent'
    consent.setAttribute('role', 'alert')
    const message = document.createElement('span')
    message.textContent = 'This workbook contains =AI() formulas. They send cell values to Claude and use your API credits, so they stay off (#N/A) until you enable them.'
    const enableButton = document.createElement('button')
    enableButton.type = 'button'
    enableButton.className = 'ai-consent__enable'
    enableButton.textContent = 'Enable AI formulas'
    enableButton.onclick = () => enable(unitId)
    const later = document.createElement('button')
    later.type = 'button'
    later.textContent = 'Not now'
    later.onclick = hideConsent
    consent.append(message, enableButton, later)
    document.body.append(consent)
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
    // A workbook that already holds =AI() formulas came from a file (a new one starts empty): ask first.
    const needsConsent = containsAiFormula(workbook.getWorkbook().getSnapshot() as never)
    allowed.set(unitId, !needsConsent)
    if (needsConsent) showConsent(unitId)
    controller?.newConversation()
  }))

  return () => {
    disposed = true
    controller?.dispose()
    controller = null
    disposables.forEach((d) => d.dispose())
  }
}
