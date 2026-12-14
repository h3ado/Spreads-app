import type { Injector } from '@univerjs/presets'
import { readFileSync } from 'node:fs'
import { PluginRuntime, type PluginRuntimeOptions } from '../../src/plugins/host'
import { PluginManager } from '../../src/plugins/manager'
import { type PluginManifest, validateManifest } from '../../src/plugins/manifest'
import { WorkbookPluginsStore } from '../../src/plugins/store'
import { memoryPluginStore } from '../../src/plugins/user-store'
import { createHeadlessEngine, type HeadlessEngine } from '../parity/engine'
import { vmWorker, type VmWorker } from '../scripts/helpers'

/** A raw manifest object (not yet checked) with sensible defaults. */
export function rawManifest(overrides: Record<string, unknown> = {}): Record<string, unknown> {
  return {
    format: 'spreadsheet-app-plugin',
    formatVersion: 1,
    id: 'com.example.probe',
    name: 'Probe',
    version: '1.0.0',
    description: 'A plugin for tests.',
    permissions: [],
    contributes: {},
    source: '// nothing',
    ...overrides,
  }
}

export function manifest(overrides: Record<string, unknown> = {}): PluginManifest {
  const result = validateManifest(rawManifest(overrides))
  if (!result.ok) throw new Error(result.errors.join('\n'))
  return result.manifest
}

export function exampleText(): string {
  return readFileSync(new URL('../../examples/plugins/text-tools.saplugin.json', import.meta.url), 'utf8')
}

/** Stand-ins for the browser's network APIs, which lockdown must remove unless network is granted. */
export const browserGlobals = () => ({
  fetch: () => Promise.resolve('fetched'),
  XMLHttpRequest: class { open() {} send() {} },
  WebSocket: class {},
  indexedDB: { open: () => 'opened' },
})

export function engineWith(values: Record<string, string | number> = {}): HeadlessEngine {
  const cellData: Record<number, Record<number, { v: string | number }>> = {}
  for (const [ref, v] of Object.entries(values)) {
    const m = /^([A-Z])(\d+)$/.exec(ref)!
    const row = Number(m[2]) - 1
    const col = m[1].charCodeAt(0) - 65
    ;(cellData[row] ??= {})[col] = { v }
  }
  return createHeadlessEngine({ workbook: { id: 'wb', sheetOrder: ['s1'], sheets: { s1: { id: 's1', name: 'Sheet1', rowCount: 3000, columnCount: 100, cellData } } } })
}

export const injectorOf = (engine: HeadlessEngine) => (engine.univerAPI as unknown as { _injector: Injector })._injector

/** A plugin runtime on a headless engine, in a vm sandbox. */
export function runtime(engine: HeadlessEngine, m: PluginManifest, options: Partial<PluginRuntimeOptions> = {}) {
  const workers: VmWorker[] = []
  const requested: boolean[] = []
  const stops: string[] = []
  const r = new PluginRuntime({
    manifest: m,
    network: false,
    api: engine.univerAPI,
    injector: injectorOf(engine),
    unitId: () => 'wb',
    createWorker: ({ allowNetwork }) => {
      requested.push(allowNetwork)
      const w = vmWorker(browserGlobals())
      workers.push(w)
      return w
    },
    onStopped: (kind, message) => stops.push(`${kind}: ${message}`),
    ...options,
  })
  return { runtime: r, workers, requested, stops }
}

/** A plugin manager on a headless engine (no UI services), with a memory user store and storage. */
export function managerOn(engine: HeadlessEngine, options: { timeouts?: { loadMs?: number; invokeMs?: number; callMs?: number } } = {}) {
  const injector = injectorOf(engine)
  const store = new WorkbookPluginsStore(injector)
  const workers: VmWorker[] = []
  const storage = new Map<string, string>()
  const manager = new PluginManager({
    univerAPI: engine.univerAPI,
    injector,
    store,
    userStore: memoryPluginStore(),
    createWorker: () => {
      const w = vmWorker(browserGlobals())
      workers.push(w)
      return w
    },
    storage: { getItem: (k) => storage.get(k) ?? null, setItem: (k, v) => void storage.set(k, v) },
    timeouts: options.timeouts,
  })
  return { manager, store, workers, storage }
}

let scratch = 10
/** Evaluates a formula in the ACTIVE workbook (the engine's own helpers keep its first workbook). */
export async function evaluateActive(engine: HeadlessEngine, formula: string): Promise<unknown> {
  const sheet = engine.univerAPI.getActiveWorkbook()!.getActiveSheet()
  const row = ++scratch
  const done = engine.univerAPI.getFormula().onCalculationResultApplied()
  sheet.getRange(row, 5).setValue(formula)
  await done
  return sheet.getSheet().getCellRaw(row, 5)?.v ?? null
}
