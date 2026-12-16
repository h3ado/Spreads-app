/**
 * Code in the sheet (src/scripts/): JavaScript scripts against a workbook API,
 * run in a sandboxed worker; the script editor (Monaco); the macro recorder;
 * buttons that run scripts; custom functions (`@customfunction`); VBA from
 * .xlsm files kept and shown read-only. Called once on the UI thread.
 *
 * Eager: the scripts store (it must claim the SHEET_SCRIPTS_PLUGIN resource
 * before a workbook loads), the Developer tab buttons, the runner and custom
 * functions. Lazy: the editor panel and Monaco (src/scripts/ui/), loaded the
 * first time the panel opens.
 *
 * @returns a function that removes everything this installed.
 */
import { IconManager, IMenuManagerService, MenuItemType } from '@univerjs/preset-sheets-core'
import type { FUniver, IDisposable, Univer } from '@univerjs/presets'
import { CommandType, ICommandService } from '@univerjs/presets'
import { createElement } from 'react'
import { Observable } from 'rxjs'
import { ScriptsController } from './controller'
import { createSandboxWorker } from './sandbox-worker'

export const SCRIPT_COMMANDS = {
  openEditor: 'scripts.open-editor',
  record: 'scripts.record-macro',
  stopRecording: 'scripts.stop-recording',
  relative: 'scripts.toggle-relative-references',
  run: 'scripts.run',
  stop: 'scripts.stop',
  macros: 'scripts.menu.macros',
  convertVba: 'scripts.convert-vba',
} as const

const icon = (...children: ReturnType<typeof createElement>[]) => () =>
  createElement('svg', { viewBox: '0 0 16 16', width: '1em', height: '1em', fill: 'none', stroke: 'currentColor', strokeWidth: 1.2, strokeLinecap: 'round', strokeLinejoin: 'round', 'aria-hidden': true }, ...children)
const path = (d: string, extra: Record<string, unknown> = {}) => createElement('path', { d, ...extra })

const ICONS: Record<string, () => ReturnType<typeof createElement>> = {
  'scripts-editor-icon': icon(path('M2 2.5h12v11H2z'), path('M5 6l-1.8 2L5 10M11 6l1.8 2L11 10M9 5.5l-2 5')),
  'scripts-record-icon': icon(createElement('circle', { cx: 8, cy: 8, r: 5.5 }), createElement('circle', { cx: 8, cy: 8, r: 2.6, fill: 'currentColor' })),
  'scripts-stop-icon': icon(createElement('circle', { cx: 8, cy: 8, r: 5.5 }), path('M6 6h4v4H6z', { fill: 'currentColor' })),
  'scripts-relative-icon': icon(path('M2.5 2.5h4v4h-4z'), path('M9.5 9.5h4v4h-4z'), path('M6.5 6.5l3 3'), path('M9.5 7.5v2h-2')),
  'scripts-run-icon': icon(path('M5 3l8 5-8 5z', { fill: 'currentColor' })),
  'scripts-macros-icon': icon(path('M2.5 3.5h7v9h-7z'), path('M4.5 6h3M4.5 8h3M4.5 10h2'), path('M11 6l2.5 2-2.5 2', { strokeWidth: 1.4 })),
}

let current: ScriptsController | null = null

/** The scripts controller of the running app (null before the grid starts). */
export function getScriptsController(): ScriptsController | null {
  return current
}

export function installScripts(engine: { univer: Univer; univerAPI: FUniver }): () => void {
  const { univer, univerAPI } = engine
  const injector = univer.__getInjector()
  const controller = new ScriptsController(univerAPI, injector, createSandboxWorker)
  current = controller
  const disposables: IDisposable[] = []
  let relative = false
  let unmount: (() => void) | null = null
  let mounting: Promise<void> | null = null
  let disposed = false

  // The panel (and Monaco) load the first time it opens.
  const ensurePanel = () => {
    mounting ??= import('./ui/mount').then(({ mountScriptsPanel }) => {
      if (!disposed) unmount = mountScriptsPanel(controller)
    })
    return mounting
  }
  disposables.push({ dispose: controller.subscribe(() => { if (controller.panelOpen) void ensurePanel() }) })

  const commands = injector.get(ICommandService)
  const register = (id: string, run: (params?: Record<string, unknown>) => boolean | Promise<boolean>) => {
    disposables.push(commands.registerCommand({ id, type: CommandType.COMMAND, handler: (_accessor, params?: Record<string, unknown>) => run(params) }))
  }
  register(SCRIPT_COMMANDS.openEditor, () => {
    controller.togglePanel()
    return true
  })
  register(SCRIPT_COMMANDS.record, () => controller.startRecording(relative))
  register(SCRIPT_COMMANDS.stopRecording, () => controller.stopRecording() !== null)
  register(SCRIPT_COMMANDS.relative, () => {
    relative = !relative
    relativeChanged.forEach((emit) => emit())
    return true
  })
  register(SCRIPT_COMMANDS.run, async (params) => {
    const name = typeof params?.name === 'string' ? params.name : controller.selectedId
    if (!name) {
      controller.openPanel()
      return false
    }
    return (await controller.run(name)).ok
  })
  register(SCRIPT_COMMANDS.stop, () => {
    controller.stop()
    return true
  })
  // Developer › Macros › Convert VBA Macros…: the dialog and the translator are a lazy chunk.
  type ConvertHost = import('./vba/ui/ConvertDialog').ConvertVbaHost
  let convertHost: ConvertHost | null = null
  let convertLoading: Promise<ConvertHost | null> | null = null
  const openConvert = () => {
    convertLoading ??= import('./vba/ui/ConvertDialog').then((module) => {
      if (!disposed) convertHost = new module.ConvertVbaHost(controller, (content, type = 'success') => univerAPI.showMessage({ content, type: type as never, duration: 8000 }))
      return convertHost
    })
    return convertLoading.then((host) => host?.show())
  }
  disposables.push({ dispose: () => convertHost?.dispose() })
  register(SCRIPT_COMMANDS.convertVba, () => {
    void openConvert()
    return true
  })

  const relativeChanged = new Set<() => void>()
  const watch = <T,>(read: () => T, extra?: Set<() => void>) => new Observable<T>((subscriber) => {
    const emit = () => subscriber.next(read())
    emit()
    const off = controller.subscribe(emit)
    extra?.add(emit)
    return () => {
      off()
      extra?.delete(emit)
    }
  })

  const icons = injector.get(IconManager)
  for (const [key, component] of Object.entries(ICONS)) disposables.push(icons.register(key, component))
  const button = (id: string, title: string, iconKey: string, tooltip: string, order: number, extra: Record<string, unknown> = {}) => ({
    [id]: { order, menuItemFactory: () => ({ id, type: MenuItemType.BUTTON, title, icon: iconKey, tooltip, ...extra }) },
  })
  injector.get(IMenuManagerService).mergeMenu({
    ribbon: {
      'ribbon.developer': {
        order: 6,
        title: 'Developer',
        'ribbon.developer.code': {
          order: 1,
          title: 'Code',
          ...button(SCRIPT_COMMANDS.openEditor, 'Scripts', 'scripts-editor-icon', 'Write, run and manage this workbook\'s scripts and custom functions', 0, { activated$: watch(() => controller.panelOpen) }),
          ...button(SCRIPT_COMMANDS.run, 'Run Script', 'scripts-run-icon', 'Run the script selected in the script editor', 1, { disabled$: watch(() => !controller.selectedId || !!controller.running) }),
          ...button(SCRIPT_COMMANDS.record, 'Record Macro', 'scripts-record-icon', 'Record what you do as a script', 2, { disabled$: watch(() => controller.recorder.recording) }),
          ...button(SCRIPT_COMMANDS.stopRecording, 'Stop Recording', 'scripts-stop-icon', 'Stop recording and open the new script', 3, { disabled$: watch(() => !controller.recorder.recording) }),
          ...button(SCRIPT_COMMANDS.relative, 'Use Relative References', 'scripts-relative-icon', 'Record ranges relative to the active cell (like Excel)', 4, { activated$: watch(() => relative, relativeChanged) }),
          [SCRIPT_COMMANDS.macros]: {
            order: 5,
            menuItemFactory: () => ({ id: SCRIPT_COMMANDS.macros, type: MenuItemType.SUBITEMS, title: 'Macros', icon: 'scripts-macros-icon', tooltip: 'VBA macros from an Excel file (.xlsm): they never run here; convert them into draft scripts' }),
            ...button(SCRIPT_COMMANDS.convertVba, 'Convert VBA Macros…', 'scripts-macros-icon', 'Show the VBA source read-only and turn each module into a draft JavaScript script to review; nothing runs until you run it', 0),
          },
        },
      },
    },
  })

  if (import.meta.env.DEV) {
    ;(window as unknown as { __scripts?: unknown }).__scripts = {
      controller,
      list: () => controller.scripts().map((s) => ({ id: s.id, name: s.name, language: s.language, length: s.source.length })),
      create: (name?: string, source?: string) => controller.create(name, source),
      source: (name: string) => controller.find(name)?.source ?? null,
      setSource: (name: string, source: string) => {
        const script = controller.find(name)
        if (script) controller.setSource(script.id, source)
        return Boolean(script)
      },
      run: (name: string) => controller.run(name),
      runSource: async (source: string, name = 'Scratch') => {
        const script = controller.find(name) ?? controller.create(name, source)
        if (!script) return null
        controller.setSource(script.id, source)
        return controller.run(script.id)
      },
      stop: () => controller.stop(),
      open: () => controller.openPanel(),
      close: () => controller.closePanel(),
      record: (useRelative = false) => controller.startRecording(useRelative),
      stopRecording: () => controller.stopRecording(),
      functions: () => controller.loadFunctions(true),
      setAllowNetwork: (allow: boolean) => controller.setAllowNetwork(allow),
      output: () => controller.output.map((line) => `${line.level}: ${line.text}`),
      vba: () => controller.vba(),
      convertVba: () => openConvert(),
    }
  }

  return () => {
    disposed = true
    unmount?.()
    disposables.forEach((d) => d.dispose())
    controller.dispose()
    if (current === controller) current = null
  }
}
