/**
 * A plugin inside its sandbox worker (the script sandbox, src/scripts/worker-core.ts, after
 * lockdown). Compiles the plugin's source once, with one global-like parameter, `plugin`:
 *
 *   plugin.registerFunction('SLUG', (text) => …)          // a declared function
 *   plugin.onCommand('titleCase', async ({ workbook }) => …)
 *   plugin.onPanel('wordcount', { open: async ({ workbook, panel }) => panel.show({ body: [...] }),
 *                                  event: async (event, { workbook, panel }) => … })
 *
 * Everything is registered while the source's top level runs; afterwards the registry is
 * closed. Handlers get a fresh context per use: the workbook API (src/scripts/client.ts;
 * what it may do is enforced on the main thread by the plugin's permissions), console, and
 * for panels `panel.show(ui)`, whose description the main thread checks before drawing it.
 *
 * No DOM, no Univer: bundled into the sandbox worker.
 */
import type { Workbook } from '../scripts/client'
import { fileNameOf, type LoadedFunctions, type ScriptConsole, ScriptFailure, toUdfValue } from '../scripts/languages'
import type { PluginInvokeKind, PluginLoadSpec, ScriptError, UdfInfo, UdfValue, WorkerToMain } from '../scripts/protocol'
import type { Compiler } from '../scripts/sandbox'

export interface PluginWorkerDeps {
  compiler: Compiler
  post(message: WorkerToMain): void
  makeConsole(): ScriptConsole
  newWorkbook(): Workbook
  /** Waits for the workbook calls sent so far; resolves to the first failed call the plugin never looked at. */
  settle(): Promise<unknown>
  describeError(error: unknown, name: string): ScriptError
}

type Handler = (...args: unknown[]) => unknown

export interface PluginRuntimeInWorker {
  load(spec: PluginLoadSpec): Promise<{ functions: LoadedFunctions; errors: ScriptError[] }>
  invoke(kind: PluginInvokeKind, target: string, event: unknown): Promise<{ ok: true } | { ok: false; error: ScriptError }>
}

export function createPluginRuntime(deps: PluginWorkerDeps): PluginRuntimeInWorker {
  let spec: PluginLoadSpec | null = null
  const functions = new Map<string, Handler>()
  const commands = new Map<string, Handler>()
  const panels = new Map<string, { open?: Handler; event?: Handler }>()
  let open = false

  const fail = (message: string) => {
    throw new Error(message)
  }

  const api = (s: PluginLoadSpec) => {
    const bare = new Map(s.functions.map((f) => [f.functionName.toUpperCase(), f]))
    const guard = (what: string) => {
      if (!open) fail(`${what} only works while the plugin loads (at the top level of its source).`)
    }
    return Object.freeze({
      id: s.id,
      name: s.name,
      version: s.version,
      permissions: Object.freeze([...s.permissions]),
      registerFunction(name: unknown, fn: unknown) {
        guard('plugin.registerFunction')
        const key = String(name).toUpperCase().replace(/^.*\./, '')
        const info = bare.get(key)
        if (!info) fail(`${String(name)} is not a function this plugin declares (contributes.functions).`)
        if (typeof fn !== 'function') fail(`plugin.registerFunction('${key}', …) needs a function.`)
        functions.set(info!.name, fn as Handler)
      },
      onCommand(id: unknown, fn: unknown) {
        guard('plugin.onCommand')
        if (typeof id !== 'string' || !s.commands.includes(id)) fail(`${String(id)} is not a command this plugin declares (contributes.commands).`)
        if (typeof fn !== 'function') fail(`plugin.onCommand('${String(id)}', …) needs a function.`)
        commands.set(id as string, fn as Handler)
      },
      onPanel(id: unknown, handlers: unknown) {
        guard('plugin.onPanel')
        if (typeof id !== 'string' || !s.panels.includes(id)) fail(`${String(id)} is not a panel this plugin declares (contributes.panels).`)
        if (typeof handlers === 'function') panels.set(id as string, { open: handlers as Handler })
        else if (handlers && typeof handlers === 'object') {
          const h = handlers as { open?: unknown; event?: unknown }
          panels.set(id as string, {
            ...(typeof h.open === 'function' ? { open: h.open as Handler } : {}),
            ...(typeof h.event === 'function' ? { event: h.event as Handler } : {}),
          })
        } else fail(`plugin.onPanel('${String(id)}', …) needs { open, event } functions.`)
      },
    })
  }

  const panelApi = (panelId: string) => Object.freeze({
    id: panelId,
    show(ui: unknown) {
      // Plain data only: the main thread checks it against the panel schema before drawing anything.
      let copy: unknown
      try {
        copy = JSON.parse(JSON.stringify(ui ?? null))
      } catch {
        fail('panel.show() needs plain data (objects, lists, text and numbers).')
      }
      deps.post({ type: 'plugin-panel', panelId, ui: copy })
    },
  })

  return {
    async load(s) {
      spec = s
      const errors: ScriptError[] = []
      const fileName = fileNameOf(s.name)
      let fn: (...args: unknown[]) => Promise<unknown>
      try {
        fn = deps.compiler.compile(fileName, ['plugin', 'console'], s.source)
      } catch (error) {
        throw new ScriptFailure(deps.describeError(error, s.name))
      }
      open = true
      try {
        await fn(api(s), deps.makeConsole())
      } catch (error) {
        throw new ScriptFailure(deps.describeError(error, s.name))
      } finally {
        open = false
      }
      for (const info of s.functions) if (!functions.has(info.name)) errors.push({ message: `${info.name} is declared but the plugin did not register it.`, script: s.name })
      const infos: UdfInfo[] = s.functions.filter((info) => functions.has(info.name))
      const loaded: LoadedFunctions = {
        infos,
        errors,
        async call(name: string, args: UdfValue[]) {
          const f = functions.get(name)
          if (!f) throw new Error(`${name} is not defined.`)
          try {
            return toUdfValue(await f(...args))
          } catch (error) {
            const detail = deps.describeError(error, s.name)
            throw new Error(detail.line ? `${detail.message} (line ${detail.line} of ${s.name})` : detail.message)
          }
        },
      }
      return { functions: loaded, errors }
    },

    async invoke(kind, target, event) {
      const s = spec
      if (!s) return { ok: false, error: { message: 'The plugin is not loaded.' } }
      let handler: Handler | undefined
      let panel: ReturnType<typeof panelApi> | null = null
      if (kind === 'command') handler = commands.get(target)
      else {
        panel = panelApi(target)
        handler = kind === 'panel-open' ? panels.get(target)?.open : panels.get(target)?.event
      }
      if (!handler) {
        // A panel with no open handler simply stays as it is; a missing command is an error.
        if (kind !== 'command') return { ok: true }
        return { ok: false, error: { message: `The plugin has no handler for the command "${target}".`, script: s.name } }
      }
      const context = Object.freeze({
        workbook: deps.newWorkbook(),
        console: deps.makeConsole(),
        panel,
        showPanel: (panelId: string, ui: unknown) => {
          if (!s.panels.includes(panelId)) fail(`${String(panelId)} is not a panel this plugin declares.`)
          panelApi(panelId).show(ui)
        },
      })
      try {
        if (kind === 'panel-event') await handler(event, context)
        else await handler(context)
        const missed = await deps.settle()
        if (missed) throw missed
        return { ok: true }
      } catch (error) {
        await deps.settle()
        return { ok: false, error: error instanceof ScriptFailure ? error.detail : deps.describeError(error, s.name) }
      }
    },
  }
}
