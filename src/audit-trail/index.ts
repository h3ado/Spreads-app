/**
 * Audit trail for sign-off (Review › Sign Off…, Review › Audit Trail). Called once on the UI
 * thread after the grid starts.
 *
 * Eager (small): the `SHEET_AUDIT_TRAIL_PLUGIN` resource and its mutation (store.ts; the
 * resource must exist when a workbook loads), the input change log (tracker.ts: it must see
 * every cell write while tracking is on), the commands and the ribbon buttons. The panel, the
 * dialogs, the reason bar, signing and the change report are a lazy chunk (runtime.tsx).
 *
 * `window.__auditTrail` (dev builds): `state()`, `signOff(input)`, `verify(id)`, `statuses()`,
 * `rows()`, `attachReason(editId, text)`, `report(options)`, `open()`, `controller()`.
 *
 * @returns a function that removes everything this installed.
 */
import { IconManager, IMenuManagerService, MenuItemType } from '@univerjs/preset-sheets-core'
import type { FUniver, IDisposable, Univer } from '@univerjs/presets'
import { CommandType, ICommandService, IResourceManagerService } from '@univerjs/presets'
import { createElement } from 'react'
import { getCollab } from '../collab/current'
import { readIntegrityView } from '../finance/integrity/view'
import { SCENARIOS_RESOURCE } from '../finance/scenarios/model'
import { buildInputIndex } from './inputs'
import { shouldAsk, type Who } from './model'
import { AuditTrailStore } from './store'
import { InputTracker } from './tracker'

type Runtime = import('./runtime').AuditTrailRuntime

export const AUDIT_COMMANDS = {
  signOff: 'audit-trail.sign-off',
  open: 'audit-trail.open',
} as const

const svg = (...children: ReturnType<typeof createElement>[]) =>
  createElement('svg', { viewBox: '0 0 16 16', width: '1em', height: '1em', fill: 'none', stroke: 'currentColor', strokeWidth: 1.2, strokeLinecap: 'round', strokeLinejoin: 'round', 'aria-hidden': true }, ...children)

/** The person editing now: the collaboration identity, else "You". */
export function currentWho(): Who {
  const user = getCollab()?.state.user
  return user ? { id: user.id, name: user.name } : { name: 'You' }
}

/** Defined names of the live-scenario inputs (src/finance/scenarios). */
function scenarioNames(json: string): string[] {
  if (!json) return []
  try {
    const items = (JSON.parse(json) as { items?: Record<string, { kind?: string; inputs?: Array<{ name?: unknown }> }> }).items ?? {}
    return Object.values(items).flatMap((item) => (item?.kind === 'set' && Array.isArray(item.inputs) ? item.inputs.map((i) => i?.name).filter((n): n is string => typeof n === 'string') : []))
  } catch {
    return []
  }
}

export function installAuditTrail(engine: { univer: Univer; univerAPI: FUniver }): () => void {
  const { univerAPI } = engine
  const injector = engine.univer.__getInjector()
  const commands = injector.get(ICommandService)
  const resources = injector.get(IResourceManagerService)
  const store = new AuditTrailStore(injector)
  const disposables: IDisposable[] = []
  let disposed = false
  let runtime: Runtime | null = null
  let loading: Promise<Runtime | null> | null = null
  const load = (): Promise<Runtime | null> => {
    loading ??= import('./runtime').then((module) => {
      if (!disposed) runtime = module.startAuditTrail(univerAPI, injector, store, tracker)
      return runtime
    })
    return loading
  }

  const tracker = new InputTracker(injector, store, {
    who: currentWho,
    buildIndex: (unitId) => {
      const view = readIntegrityView(injector, unitId)
      if (!view) return null
      const hook = resources.getAllResourceHooks().find((h) => h.pluginName === SCENARIOS_RESOURCE)
      let json = ''
      try {
        json = hook?.toJson(unitId) ?? ''
      } catch {
        json = ''
      }
      return buildInputIndex(view, { scenarioNames: scenarioNames(json), marked: store.get(unitId).settings.marked })
    },
    onEdit: (unitId, edit) => {
      if (shouldAsk(store.get(unitId).settings, edit)) void load().then((r) => r?.askReason(unitId, edit))
    },
  })
  disposables.push(tracker)
  disposables.push(univerAPI.addEvent(univerAPI.Event.WorkbookCreated, () => tracker.invalidate()))

  const icons = injector.get(IconManager)
  disposables.push(
    // A pen stroke over a line, with a tick: signed off.
    icons.register('audit-signoff-icon', () => svg(
      createElement('path', { key: 'a', d: 'M2 13.5h12' }),
      createElement('path', { key: 'b', d: 'M3 10.5c1.5-3 2.5-3 3 0s1.5 1 2.5-1' }),
      createElement('path', { key: 'c', d: 'M10 4.5l1.5 1.5 3-3.5' }),
    )),
    // A list with a magnifier: the audit trail.
    icons.register('audit-trail-icon', () => svg(
      createElement('path', { key: 'a', d: 'M2.5 3.5h7M2.5 6.5h5M2.5 9.5h4' }),
      createElement('circle', { key: 'b', cx: 10.5, cy: 10, r: 2.5 }),
      createElement('path', { key: 'c', d: 'M12.3 11.8l2 2' }),
    )),
  )
  const register = (id: string, run: (r: Runtime) => unknown) => {
    disposables.push(commands.registerCommand({
      id,
      type: CommandType.COMMAND,
      handler: () => {
        void load().then((r) => r && run(r))
        return true
      },
    }))
  }
  register(AUDIT_COMMANDS.signOff, (r) => r.controller.openSignOff())
  register(AUDIT_COMMANDS.open, (r) => r.controller.openPanel())
  const button = (id: string, order: number, title: string, tooltip: string, icon: string) => ({
    [id]: { order, menuItemFactory: () => ({ id, type: MenuItemType.BUTTON, title, tooltip, icon }) },
  })
  injector.get(IMenuManagerService).mergeMenu({
    ribbon: {
      'ribbon.review': {
        'ribbon.review.signoff': {
          order: 8,
          title: 'Sign-Off',
          ...button(AUDIT_COMMANDS.signOff, 0, 'Sign Off…', 'Save this workbook as a pinned, named version signed off by you (preparer, reviewer or approver) with a SHA-256 of the file. Recorded on this computer; not a legal e-signature', 'audit-signoff-icon'),
          ...button(AUDIT_COMMANDS.open, 1, 'Audit Trail', 'Sign-offs (verify, superseded), the log of changes to input cells with who, when and why, and a change report between two sign-offs', 'audit-trail-icon'),
        },
      },
    },
  })

  if (import.meta.env.DEV) {
    const ctl = async () => (await load())?.controller ?? null
    ;(window as unknown as { __auditTrail?: unknown }).__auditTrail = {
      state: () => store.get(univerAPI.getActiveWorkbook()?.getId() ?? ''),
      signOff: async (input: Parameters<import('./runtime').AuditTrailController['signOff']>[0]) => (await ctl())?.signOff(input),
      verify: async (id: string) => (await ctl())?.verify(id),
      statuses: async () => (await ctl())?.statuses(),
      rows: async () => (await ctl())?.rows(),
      attachReason: async (editId: string, text: string) => (await ctl())?.attachReason(editId, text),
      report: async (options: Parameters<import('./runtime').AuditTrailController['createReport']>[0]) => (await ctl())?.createReport(options),
      open: async () => (await ctl())?.openPanel(),
      controller: ctl,
    }
  }

  return () => {
    disposed = true
    runtime?.dispose()
    runtime = null
    disposables.forEach((d) => d.dispose())
    store.dispose()
    if (import.meta.env.DEV) delete (window as unknown as { __auditTrail?: unknown }).__auditTrail
  }
}
