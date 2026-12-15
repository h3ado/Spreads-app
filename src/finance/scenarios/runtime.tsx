/**
 * The scenario tools, loaded on first use: the service (on top of the what-if chunk's
 * evaluator and data tables), the dialogs, and `window.__scenarios` in dev builds.
 */
import type { FUniver, Univer } from '@univerjs/presets'
import { createRoot, type Root } from 'react-dom/client'
import { notify } from '../../audit/sheet'
import { loadWhatIf } from '../../whatif/current'
import type { WhatIfService } from '../../whatif/service'
import { rangeText } from '../../whatif/refs'
import type { ScenarioDialogKind } from './index'
import type { Generator, ScenarioValue } from './model'
import { type GridRequest, type GridResult, ScenarioError, ScenarioService, type TornadoRequest } from './service'
import type { ScenarioStore } from './store'
import { DialogHost } from './ui/dialogs'

type Engine = { univer: Univer; univerAPI: FUniver }

export interface GridRun {
  done: number
  total: number
  running: boolean
  cancelled: boolean
}

export class ScenarioController {
  private root: Root | null = null
  private element: HTMLElement | null = null
  private readonly listeners = new Set<() => void>()
  private version = 0
  private returnFocus: HTMLElement | null = null
  private service_: ScenarioService | null = null
  private loading: Promise<ScenarioService> | null = null
  dialog: ScenarioDialogKind | null = null
  /** Selection when the dialog opened, as text (e.g. `C6:C7`). */
  selection = ''
  grid: GridRun | null = null
  private cancelGrid = false
  private disposed = false

  constructor(readonly engine: Engine, readonly store: ScenarioStore) {
    this.disposeStore = store.subscribe(() => this.changed())
  }

  private readonly disposeStore: () => void

  /** The service, once the what-if chunk (the evaluator and data tables) is loaded. */
  service(): Promise<ScenarioService> {
    this.loading ??= loadWhatIf().then((whatIf) => {
      if (!whatIf) throw new ScenarioError('What-if analysis is not available, so scenarios cannot be calculated.')
      const host: WhatIfService = whatIf.service
      this.service_ = new ScenarioService(this.engine.univerAPI, this.store, {
        evaluator: (unitId) => host.evaluator(unitId),
        settled: () => host.settled(),
        createDataTable: (sheetId, table, unitId) => host.createDataTable(sheetId, table, unitId),
      })
      this.changed()
      return this.service_
    })
    return this.loading
  }

  /** The service if it is ready (the dialogs render after `open` has awaited it). */
  get svc(): ScenarioService | null {
    return this.service_
  }

  readonly subscribe = (listener: () => void): (() => void) => {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  readonly getVersion = (): number => this.version

  changed(): void {
    this.version++
    for (const listener of [...this.listeners]) listener()
  }

  async guard<T>(action: () => T | Promise<T>): Promise<T | undefined> {
    try {
      return await action()
    } catch (error) {
      notify(this.engine, error instanceof Error ? error.message : String(error), 'error')
      return undefined
    }
  }

  unitId(): string {
    const fWorkbook = this.engine.univerAPI.getActiveWorkbook()
    if (!fWorkbook) throw new ScenarioError('No workbook is open.')
    return fWorkbook.getId()
  }

  async open(kind: ScenarioDialogKind): Promise<void> {
    await this.service()
    if (this.disposed) return
    const fWorkbook = this.engine.univerAPI.getActiveWorkbook()
    const range = fWorkbook?.getActiveSheet().getSelection()?.getActiveRange()?.getRange()
    this.selection = range ? rangeText(range) : ''
    if (!this.root) {
      this.element = document.createElement('div')
      this.element.className = 'scn-root'
      document.body.appendChild(this.element)
      this.root = createRoot(this.element)
      this.root.render(<DialogHost controller={this} />)
    }
    if (!this.dialog) this.returnFocus = document.activeElement instanceof HTMLElement ? document.activeElement : null
    this.dialog = kind
    this.changed()
  }

  close(): void {
    if (this.grid?.running) this.cancelGrid = true
    this.dialog = null
    this.changed()
    const back = this.returnFocus
    this.returnFocus = null
    // Back to where the user was (usually the grid).
    setTimeout(() => back?.focus?.(), 0)
  }

  async switchTo(name: string): Promise<void> {
    const svc = await this.service()
    await svc.switchTo(name, this.unitId())
  }

  /** Runs a grid in the background with progress; writes it unless cancelled. */
  async runGrid(request: GridRequest, mode: 'values' | 'table', at?: string): Promise<GridResult | null> {
    const svc = await this.service()
    const unitId = this.unitId()
    this.cancelGrid = false
    this.grid = { done: 0, total: 0, running: true, cancelled: false }
    this.changed()
    try {
      const result = await svc.computeGrid(request, {
        onProgress: (done, total) => {
          this.grid = { done, total, running: true, cancelled: false }
          this.changed()
        },
        isCancelled: () => this.cancelGrid,
      }, unitId)
      if (result.cancelled) {
        this.grid = { ...(this.grid ?? { done: 0, total: 0 }), running: false, cancelled: true }
        this.changed()
        return null
      }
      await svc.writeGrid(result, mode, at, unitId)
      this.grid = { done: result.values.length * result.columnValues.length, total: result.rowValues.length * result.columnValues.length, running: false, cancelled: false }
      this.changed()
      return result
    } catch (error) {
      this.grid = null
      this.changed()
      throw error
    }
  }

  cancel(): void {
    this.cancelGrid = true
  }

  dispose(): void {
    this.disposed = true
    this.disposeStore()
    const root = this.root
    this.root = null
    if (root) queueMicrotask(() => root.unmount())
    this.element?.remove()
    this.listeners.clear()
  }

  /** `window.__scenarios` in dev builds: everything the dialogs do, by name. */
  readonly api = {
    open: (kind: ScenarioDialogKind) => this.open(kind),
    close: () => this.close(),
    current: async () => (await this.service()).current(this.unitId()),
    active: async () => (await this.service()).activeScenario(this.unitId()),
    createSet: async (inputs: string[], scenarios?: string[]) => (await this.service()).createSet(inputs, { scenarios }, this.unitId()),
    addInputs: async (inputs: string[]) => (await this.service()).addInputs(inputs, this.unitId()),
    removeInput: async (name: string) => (await this.service()).removeInput(name, this.unitId()),
    addScenario: async (name: string, copyFrom?: string) => (await this.service()).addScenario(name, copyFrom, this.unitId()),
    renameScenario: async (from: string, to: string) => (await this.service()).renameScenario(from, to, this.unitId()),
    deleteScenario: async (name: string) => (await this.service()).deleteScenario(name, this.unitId()),
    setValues: async (values: Record<string, Record<string, ScenarioValue>>) => (await this.service()).setValues(values, this.unitId()),
    insertBlock: async (at?: string) => (await this.service()).insertBlock(at, this.unitId()),
    linkInputs: async (names?: string[]) => (await this.service()).linkInputs(names, this.unitId()),
    unlinkInputs: async (names?: string[]) => (await this.service()).unlinkInputs(names, this.unitId()),
    deleteSet: async () => (await this.service()).deleteSet(this.unitId()),
    switchTo: (name: string) => this.switchTo(name),
    compare: async (outputs: string[], scenarios?: string[]) => (await this.service()).compare(outputs, this.unitId(), scenarios),
    compareReport: async (outputs: string[], scenarios?: string[], notebook = false) => {
      const { sheetId, result, notebookId } = await (await this.service()).compareReport(outputs, this.unitId(), scenarios, { notebook })
      return { sheetId, notebookId, scenarios: result.scenarios, values: result.values }
    },
    tornado: async (request: TornadoRequest) => {
      const result = await (await this.service()).tornado(request, this.unitId())
      return { ...result, rows: result.rows.map((row) => ({ label: row.label, low: row.low, high: row.high, outputLow: row.outputLow, outputHigh: row.outputHigh, swing: row.swing })) }
    },
    recomputeTornado: async (id: string) => (await this.service()).recomputeTornado(id, this.unitId()).then((r) => ({ id: r.id, base: r.base })),
    tornados: async () => (await this.service()).tornados(this.unitId()).map((t) => ({ id: t.id, status: t.status, sheetName: t.sheetName, output: t.outputLabel })),
    grid: async (request: GridRequest, mode: 'values' | 'table' = 'values', at?: string) => {
      const result = await this.runGrid(request, mode, at)
      return result && { rowValues: result.rowValues, columnValues: result.columnValues, values: result.values }
    },
  }
}

export function startScenarios(engine: Engine, store: ScenarioStore): ScenarioController {
  return new ScenarioController(engine, store)
}

export type { Generator }
