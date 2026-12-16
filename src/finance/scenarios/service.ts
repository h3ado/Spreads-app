/**
 * Live scenarios and sensitivity analysis as operations on a workbook, with no user
 * interface. The Finance tab's dialogs and `window.__scenarios` call this; so do the
 * tests, against the headless engine.
 *
 *  - The scenario set (model.ts) and its "Scenario inputs" block: inputs are defined
 *    names; the block's selector cell drives a Live column of INDEX/MATCH formulas;
 *    Link inputs points each input cell at its Live cell. Switching scenario is one
 *    ordinary edit of the selector cell, so it is live, undoable and non-destructive.
 *  - Compare, tornado and the two-way grid never switch anything: every other scenario,
 *    low/high and grid point is calculated by the what-if scratch evaluator in the formula
 *    worker (src/whatif/scratch.ts), so nothing flickers and nothing reaches the undo stack
 *    until a report is written — and writing a report is one undo step.
 *
 * Every change is one undo step: the commands and mutations it runs are grouped with
 * Univer's undo groups (`scenarios:<label>#n`, named in the Undo History).
 */
import type { FUniver, ICellData, Injector, IStyleData } from '@univerjs/presets'
import { ICommandService, IUndoRedoService } from '@univerjs/presets'
import { SetRangeValuesCommand } from '@univerjs/sheets'
import { IFunctionService } from '@univerjs/engine-formula'
import { Grid } from '../../analysis/toolpak/grid'
import { WorkbookAccess } from '../../analysis/workbook'
import { nameFromLabel, rangeOfRefersTo, validateName, WORKBOOK_SCOPE } from '../../audit/names/logic'
import { type Block, newBlock, newNotebook } from '../../notebook/model'
import { SET_NOTEBOOK_MUTATION, type SetNotebookParams } from '../../notebook/store'
import { altNumber } from '../../charts/alt-text'
import { drawReportCharts } from '../../risk/charts'
import type { ReportChart } from '../../risk/reports'
import { resolveRange, type ResolvedInput, tornadoCases, tornadoRows, type TornadoRow } from '../../risk/sensitivity'
import type { DataTable } from '../../whatif/datatable'
import type { Evaluator } from '../../whatif/evaluator'
import {
  cellKey, cellName, cellOfValue, type CellRef, type CellValue, parseCellList, parseCellRef, quoteSheetName, type SheetInfo, valueOfCell,
} from '../../whatif/refs'
import {
  BLOCK_NAMES, blockLayout, type BlockLayout, DEFAULT_SCENARIOS, generate, type Generator, gridCases, MAX_GRID, MAX_INPUTS, MAX_SCENARIOS, newId,
  newSet, type SavedTornado, scenarioByName, scenarioNameProblem, scenarioRange, type ScenarioSet, type ScenarioValue, stamp, statusFormula,
  type TornadoInputSpec,
} from './model'
import type { ScenarioStore } from './store'

/** A problem the user can fix: shown as it is. */
export class ScenarioError extends Error {}

/** What this needs from the what-if service (src/whatif/service.ts): the evaluator, pending calculation, live data tables. */
export interface ScenarioHost {
  evaluator(unitId: string): Evaluator
  settled(): Promise<void>
  createDataTable?(sheetId: string, table: Omit<DataTable, 'id'>, unitId: string): DataTable
}

export interface ResolvedCell {
  cell: CellRef
  /** The defined name, or the address with the sheet. */
  label: string
}

export interface CompareResult {
  scenarios: string[]
  outputs: ResolvedCell[]
  /** `values[output][scenario]`. */
  values: CellValue[][]
}

export interface TornadoRequest {
  output: string
  /** Defaults to every input of the scenario set. */
  inputs?: Array<string | { ref: string; mode?: TornadoInputSpec['mode']; percent?: number; low?: number; high?: number }>
  /** Default ± change for inputs given without one (0.1 = ±10%). */
  percent?: number
  /** Where the data table goes (its top-left cell); default a new sheet. */
  at?: string
}

export interface TornadoResult {
  id: string
  sheetId: string
  base: CellValue
  rows: TornadoRow[]
  chartId: string | null
}

export interface GridAxis {
  input: string
  generator: Generator
}

export interface GridRequest {
  output: string
  rows: GridAxis
  columns: GridAxis
}

export interface GridResult {
  output: ResolvedCell
  rowInput: ResolvedCell
  columnInput: ResolvedCell
  rowValues: number[]
  columnValues: number[]
  /** `values[row][column]`; missing rows when cancelled. */
  values: CellValue[][]
  cancelled: boolean
  computedAt: number
  /** Inputs' values when computed, for the "computed at" note. */
  baseRow: CellValue
  baseColumn: CellValue
}

export interface GridOptions {
  onProgress?: (done: number, total: number) => void
  isCancelled?: () => boolean
}

type CellMatrix = Record<number, Record<number, ICellData>>

const STYLES: Record<string, IStyleData> = {
  title: { bl: 1 },
  selector: { bl: 1, bg: { rgb: '#FFF2CC' }, bd: { t: { s: 1, cl: { rgb: '#7F7F7F' } }, b: { s: 1, cl: { rgb: '#7F7F7F' } }, l: { s: 1, cl: { rgb: '#7F7F7F' } }, r: { s: 1, cl: { rgb: '#7F7F7F' } } } },
  header: { bl: 1, bg: { rgb: '#DDEBF7' } },
  label: {},
  // Finance convention: typed-in inputs are blue.
  value: { cl: { rgb: '#0000FF' } },
  live: { bl: 1 },
  note: { it: 1, cl: { rgb: '#595959' } },
}

/** A colour scale people with colour-vision deficiency can read (orange, white, blue), with dark text on every tint. */
const COLOR_SCALE = ['#F4B183', '#FFFFFF', '#9DC3E6']

let groups = 0

export class ScenarioService {
  readonly access: WorkbookAccess
  private readonly injector: Injector
  private readonly commands: ICommandService
  private readonly undoRedo: IUndoRedoService

  constructor(readonly api: FUniver, readonly store: ScenarioStore, private readonly host: ScenarioHost) {
    this.access = new WorkbookAccess(api)
    this.injector = this.access.injector
    this.commands = this.injector.get(ICommandService)
    this.undoRedo = this.injector.get(IUndoRedoService)
  }

  activeUnitId(): string {
    return this.access.activeUnitId()
  }

  // ------------------------------------------------------------------ helpers

  private fWorkbook(unitId: string) {
    const fWorkbook = this.api.getWorkbook(unitId)
    if (!fWorkbook) throw new ScenarioError('The workbook is not open.')
    return fWorkbook
  }

  sheets(unitId: string): SheetInfo[] {
    return this.access.sheets(unitId)
  }

  /** Runs `work` as one undo step named `label`. */
  private async step<T>(unitId: string, label: string, work: () => T | Promise<T>): Promise<T> {
    const group = this.undoRedo.beginUndoRedoGroup(unitId, `scenarios:${label}#${++groups}`, 'append')
    try {
      return await work()
    } finally {
      group.dispose()
    }
  }

  private save(unitId: string, set: ScenarioSet): void {
    this.store.set(unitId, set.id, set)
  }

  private formatOf(unitId: string, cell: CellRef): string | null {
    const styles = this.access.workbook(unitId).getWorkbook().getStyles()
    return styles.getStyleByCell(this.access.raw(unitId, cell))?.n?.pattern ?? null
  }

  /** Defined names of the workbook that point at one cell, by lower-case name. */
  private namedCells(unitId: string): Map<string, { name: string; cell: CellRef }> {
    const out = new Map<string, { name: string; cell: CellRef }>()
    const sheets = this.sheets(unitId)
    for (const item of this.fWorkbook(unitId).getDefinedNames()) {
      const target = rangeOfRefersTo(item.getFormulaOrRefString())
      if (!target || target.range.startRow !== target.range.endRow || target.range.startColumn !== target.range.endColumn) continue
      const sheet = target.sheet ? sheets.find((s) => s.name.toLowerCase() === target.sheet!.toLowerCase()) : sheets[0]
      if (!sheet) continue
      out.set(item.getName().toLowerCase(), { name: item.getName(), cell: { sheetId: sheet.id, row: target.range.startRow, column: target.range.startColumn } })
    }
    return out
  }

  /** The range a defined name refers to (any size), or null. */
  private namedRange(unitId: string, name: string): ({ sheetId: string } & BlockLayout['range']) | null {
    const item = this.fWorkbook(unitId).getDefinedName(name)
    if (!item) return null
    const target = rangeOfRefersTo(item.getFormulaOrRefString())
    if (!target) return null
    const sheet = target.sheet ? this.sheets(unitId).find((s) => s.name.toLowerCase() === target.sheet!.toLowerCase()) : this.sheets(unitId)[0]
    return sheet ? { sheetId: sheet.id, ...target.range } : null
  }

  /** A cell named by a defined name or a reference (`C6`, `Model!$C$6`). */
  resolve(unitId: string, text: string, sheetId = this.access.activeSheetId(unitId)): ResolvedCell {
    const trimmed = text.trim().replace(/^=/, '')
    if (!trimmed) throw new ScenarioError('Enter a cell or a defined name.')
    const named = this.namedCells(unitId).get(trimmed.toLowerCase())
    if (named) return { cell: named.cell, label: named.name }
    const cell = parseCellRef(trimmed, this.sheets(unitId), sheetId)
    if (!cell) throw new ScenarioError(`"${trimmed}" is not a cell or a defined name of one cell.`)
    return { cell, label: this.describe(unitId, cell) }
  }

  /** How reports name a cell: its defined name, else `Sheet!C6` (with the text to its left when there is some). */
  describe(unitId: string, cell: CellRef): string {
    for (const { name, cell: named } of this.namedCells(unitId).values()) if (cellKey(named) === cellKey(cell)) return name
    const address = `${quoteSheetName(this.access.sheetName(unitId, cell.sheetId))}!${cellName(cell)}`
    const label = this.leftLabel(unitId, cell)
    return label ? `${label} (${address})` : address
  }

  private leftLabel(unitId: string, cell: CellRef): string {
    const sheet = this.access.sheet(unitId, cell.sheetId)
    for (let column = cell.column - 1; column >= 0; column--) {
      const value = valueOfCell(sheet.getCellRaw(cell.row, column))
      if (typeof value === 'string' && value.trim()) return value.trim()
    }
    return ''
  }

  /**
   * Waits for pending calculation, and then (briefly) until formula cells among `cells` have a
   * value: an input linked a moment ago is a formula whose first result may still be on its way.
   */
  private async calculated(unitId: string, cells: CellRef[]): Promise<void> {
    await this.host.settled()
    for (let tries = 0; tries < 20; tries++) {
      if (!cells.some((cell) => this.access.hasFormula(unitId, cell) && this.access.value(unitId, cell) === null)) return
      await new Promise((resolve) => setTimeout(resolve, 100))
      await this.host.settled()
    }
  }

  // ------------------------------------------------------------------ the set

  /** The workbook's scenario set, its values refreshed from the block when there is one. */
  current(unitId = this.activeUnitId()): ScenarioSet | null {
    const set = this.store.primary(unitId)
    if (!set) return null
    const block = this.readBlock(unitId, set)
    if (!block) return set
    const values: ScenarioSet['values'] = {}
    for (const input of set.inputs) {
      values[input.name] = {}
      for (const scenario of set.scenarios) values[input.name][scenario.id] = block.values.get(input.name.toLowerCase())?.get(scenario.name.toLowerCase()) ?? set.values[input.name]?.[scenario.id] ?? null
    }
    const active = block.active ? scenarioByName(set, block.active)?.id ?? set.active : set.active
    return { ...set, values, active }
  }

  /** The active scenario's name (the selector cell's value when the block exists). */
  activeScenario(unitId = this.activeUnitId()): string | null {
    const set = this.current(unitId)
    if (!set) return null
    return set.scenarios.find((s) => s.id === set.active)?.name ?? null
  }

  /** Where the block is (from its defined names), and its values by input and scenario name. */
  readBlock(unitId: string, set: ScenarioSet): { sheetId: string; row: number; column: number; selector: CellRef; active: string | null; values: Map<string, Map<string, ScenarioValue>> } | null {
    if (!set.block) return null
    const selector = this.namedRange(unitId, BLOCK_NAMES.active)
    const header = this.namedRange(unitId, BLOCK_NAMES.names)
    const inputs = this.namedRange(unitId, BLOCK_NAMES.inputs)
    if (!selector || !header || !inputs || header.sheetId !== selector.sheetId || inputs.sheetId !== selector.sheetId) return null
    const sheet = this.access.sheet(unitId, selector.sheetId)
    const text = (row: number, column: number) => {
      const v = valueOfCell(sheet.getCellRaw(row, column))
      return v === null ? '' : String(v).trim()
    }
    const values = new Map<string, Map<string, ScenarioValue>>()
    for (let row = inputs.startRow; row <= inputs.endRow; row++) {
      const name = text(row, inputs.startColumn).toLowerCase()
      if (!name) continue
      const byScenario = new Map<string, ScenarioValue>()
      for (let column = header.startColumn; column <= header.endColumn; column++) {
        const value = valueOfCell(sheet.getCellRaw(row, column))
        byScenario.set(text(header.startRow, column).toLowerCase(), typeof value === 'boolean' ? String(value).toUpperCase() : value)
      }
      values.set(name, byScenario)
    }
    const active = text(selector.startRow, selector.startColumn) || null
    return {
      sheetId: selector.sheetId,
      row: selector.startRow,
      column: selector.startColumn - 1,
      selector: { sheetId: selector.sheetId, row: selector.startRow, column: selector.startColumn },
      active,
      values,
    }
  }

  /** The cell each input name refers to. */
  inputCells(unitId: string, set: ScenarioSet): Map<string, CellRef> {
    const named = this.namedCells(unitId)
    const out = new Map<string, CellRef>()
    for (const input of set.inputs) {
      const found = named.get(input.name.toLowerCase())
      if (found) out.set(input.name, found.cell)
    }
    return out
  }

  /**
   * Inputs given as defined names or cells; cells without a name get one (from the label to
   * their left, else `Input_C6`). Returns the names and the defined-name changes to make.
   */
  private nameInputs(unitId: string, refs: string[], sheetId: string, taken: Set<string>): Array<{ name: string; cell: CellRef; create?: string }> {
    const named = this.namedCells(unitId)
    const existing = this.fWorkbook(unitId).getDefinedNames().map((item) => ({ id: item.getName(), name: item.getName(), scope: WORKBOOK_SCOPE }))
    const functions = this.injector.has(IFunctionService) ? this.injector.get(IFunctionService) : null
    const isFunction = (name: string) => !!functions?.hasExecutor(name.toUpperCase() as never)
    const out: Array<{ name: string; cell: CellRef; create?: string }> = []
    // Names stay as they are; references (cells or ranges) become one entry per cell.
    const items: Array<{ named: { name: string; cell: CellRef } } | { cell: CellRef }> = []
    for (const ref of refs.map((r) => r.trim()).filter(Boolean)) {
      const byName = named.get(ref.replace(/^=/, '').toLowerCase())
      if (byName) {
        items.push({ named: byName })
        continue
      }
      const cells = parseCellList(ref, this.sheets(unitId), sheetId, MAX_INPUTS)
      if (!cells?.length) throw new ScenarioError(`"${ref}" is not a cell, a range or a defined name of one cell.`)
      for (const cell of cells) items.push({ cell })
    }
    for (const item of items) {
      let cell: CellRef
      let name: string
      let create: string | undefined
      if ('named' in item) {
        cell = item.named.cell
        name = item.named.name
      } else {
        cell = item.cell
        const already = [...named.values()].find((n) => cellKey(n.cell) === cellKey(cell))
        if (already) name = already.name
        else {
          const label = nameFromLabel(this.leftLabel(unitId, cell))
          // A label that is a function's name (Growth, Rate…) cannot be a defined name.
          const base = label ? (isFunction(label) ? `${label}_input` : label) : `Input_${cellName(cell)}`
          name = base
          for (let n = 2; validateName(name, existing, WORKBOOK_SCOPE, { isFunction }) !== null || taken.has(name.toLowerCase()); n++) name = `${base}_${n}`
          create = `${quoteSheetName(this.access.sheetName(unitId, cell.sheetId))}!${cellName(cell, true)}`
          existing.push({ id: name, name, scope: WORKBOOK_SCOPE })
        }
      }
      if (taken.has(name.toLowerCase())) continue
      if (this.access.hasFormula(unitId, cell) && !this.isLinkFormula(unitId, cell)) {
        throw new ScenarioError(`${name} holds a formula; scenario inputs must be typed-in values.`)
      }
      taken.add(name.toLowerCase())
      out.push({ name, cell, ...(create ? { create } : {}) })
    }
    return out
  }

  private isLinkFormula(unitId: string, cell: CellRef): boolean {
    const set = this.store.primary(unitId)
    if (!set) return false
    for (const name of Object.keys(set.linked)) {
      const at = this.inputCells(unitId, set).get(name)
      if (at && cellKey(at) === cellKey(cell)) return true
    }
    return false
  }

  /** Creates the workbook's scenario set (Base, Bull and Bear, every value starting at the input's value). */
  async createSet(refs: string[], options: { scenarios?: string[]; sheetId?: string } = {}, unitId = this.activeUnitId()): Promise<ScenarioSet> {
    if (this.store.primary(unitId)) throw new ScenarioError('This workbook already has a scenario set. Add inputs or scenarios to it instead.')
    const names = options.scenarios?.length ? options.scenarios : [...DEFAULT_SCENARIOS]
    if (names.length > MAX_SCENARIOS) throw new ScenarioError(`At most ${MAX_SCENARIOS} scenarios.`)
    const inputs = this.nameInputs(unitId, refs, options.sheetId ?? this.access.activeSheetId(unitId), new Set())
    if (inputs.length > MAX_INPUTS) throw new ScenarioError(`At most ${MAX_INPUTS} inputs.`)
    let set = newSet(newId('set-'), inputs.map(({ name, cell }) => ({ name, value: this.scalar(unitId, cell) })), names)
    // Names checked like the dialog would.
    const probe = { ...set, scenarios: [] as ScenarioSet['scenarios'] }
    for (const scenario of set.scenarios) {
      const problem = scenarioNameProblem(probe, scenario.name)
      if (problem) throw new ScenarioError(problem)
      probe.scenarios.push(scenario)
    }
    await this.step(unitId, 'Create scenario set', () => {
      for (const input of inputs) if (input.create) this.fWorkbook(unitId).insertDefinedName(input.name, input.create)
      this.save(unitId, set)
    })
    set = this.store.primary(unitId)!
    return set
  }

  private scalar(unitId: string, cell: CellRef): ScenarioValue {
    const value = this.access.value(unitId, cell)
    return typeof value === 'boolean' ? String(value).toUpperCase() : value
  }

  private requireSet(unitId: string): ScenarioSet {
    const set = this.current(unitId)
    if (!set) throw new ScenarioError('This workbook has no scenario set yet. Create one in Finance › Scenarios….')
    return set
  }

  /** Applies a change to the set (and rewrites the block when there is one) as one undo step. */
  private async change(unitId: string, label: string, edit: (set: ScenarioSet) => ScenarioSet, before?: () => void): Promise<ScenarioSet> {
    const set = this.requireSet(unitId)
    const next = edit(structuredClone(set))
    await this.step(unitId, label, () => {
      before?.()
      if (set.block) this.writeBlock(unitId, next, set)
      this.save(unitId, next)
    })
    return this.current(unitId)!
  }

  async addInputs(refs: string[], unitId = this.activeUnitId(), sheetId?: string): Promise<ScenarioSet> {
    const set = this.requireSet(unitId)
    const taken = new Set(set.inputs.map((input) => input.name.toLowerCase()))
    const added = this.nameInputs(unitId, refs, sheetId ?? this.access.activeSheetId(unitId), taken)
    if (!added.length) throw new ScenarioError('Those inputs are already in the scenario set.')
    if (set.inputs.length + added.length > MAX_INPUTS) throw new ScenarioError(`At most ${MAX_INPUTS} inputs.`)
    return this.change(unitId, 'Add scenario inputs', (next) => {
      for (const { name, cell } of added) {
        next.inputs.push({ name })
        const value = this.scalar(unitId, cell)
        next.values[name] = Object.fromEntries(next.scenarios.map((s) => [s.id, value]))
      }
      return next
    }, () => {
      for (const input of added) if (input.create) this.fWorkbook(unitId).insertDefinedName(input.name, input.create)
    })
  }

  async removeInput(name: string, unitId = this.activeUnitId()): Promise<ScenarioSet> {
    const set = this.requireSet(unitId)
    const input = set.inputs.find((i) => i.name.toLowerCase() === name.toLowerCase())
    if (!input) throw new ScenarioError(`${name} is not an input of the scenario set.`)
    if (set.inputs.length === 1) throw new ScenarioError('A scenario set needs at least one input. Delete the set instead.')
    return this.change(unitId, 'Remove scenario input', (next) => {
      next.inputs = next.inputs.filter((i) => i.name !== input.name)
      delete next.values[input.name]
      delete next.linked[input.name]
      return next
    }, () => this.restoreLinks(unitId, set, [input.name]))
  }

  async addScenario(name: string, copyFrom?: string, unitId = this.activeUnitId()): Promise<ScenarioSet> {
    const set = this.requireSet(unitId)
    const problem = scenarioNameProblem(set, name)
    if (problem) throw new ScenarioError(problem)
    if (set.scenarios.length >= MAX_SCENARIOS) throw new ScenarioError(`At most ${MAX_SCENARIOS} scenarios.`)
    const source = (copyFrom ? scenarioByName(set, copyFrom) : undefined) ?? set.scenarios[0]
    const id = newId('s')
    return this.change(unitId, `Add scenario ${name.trim()}`, (next) => {
      next.scenarios.push({ id, name: name.trim() })
      for (const input of next.inputs) next.values[input.name][id] = next.values[input.name]?.[source.id] ?? null
      return next
    })
  }

  async renameScenario(from: string, to: string, unitId = this.activeUnitId()): Promise<ScenarioSet> {
    const set = this.requireSet(unitId)
    const scenario = scenarioByName(set, from)
    if (!scenario) throw new ScenarioError(`There is no scenario called "${from}".`)
    const problem = scenarioNameProblem(set, to, scenario.id)
    if (problem) throw new ScenarioError(problem)
    return this.change(unitId, `Rename scenario ${from}`, (next) => {
      next.scenarios = next.scenarios.map((s) => (s.id === scenario.id ? { ...s, name: to.trim() } : s))
      return next
    })
  }

  async deleteScenario(name: string, unitId = this.activeUnitId()): Promise<ScenarioSet> {
    const set = this.requireSet(unitId)
    const scenario = scenarioByName(set, name)
    if (!scenario) throw new ScenarioError(`There is no scenario called "${name}".`)
    if (set.scenarios.length === 1) throw new ScenarioError('A scenario set needs at least one scenario.')
    return this.change(unitId, `Delete scenario ${scenario.name}`, (next) => {
      next.scenarios = next.scenarios.filter((s) => s.id !== scenario.id)
      for (const input of next.inputs) delete next.values[input.name]?.[scenario.id]
      if (next.active === scenario.id) next.active = next.scenarios[0].id
      return next
    })
  }

  /** Sets values: `values[inputName][scenarioName]`. One undo step. */
  async setValues(values: Record<string, Record<string, ScenarioValue>>, unitId = this.activeUnitId()): Promise<ScenarioSet> {
    const set = this.requireSet(unitId)
    for (const [inputName, row] of Object.entries(values)) {
      if (!set.inputs.some((i) => i.name === inputName)) throw new ScenarioError(`${inputName} is not an input of the scenario set.`)
      for (const scenarioName of Object.keys(row)) if (!scenarioByName(set, scenarioName)) throw new ScenarioError(`There is no scenario called "${scenarioName}".`)
    }
    return this.change(unitId, 'Edit scenario values', (next) => {
      for (const [inputName, row] of Object.entries(values)) {
        for (const [scenarioName, value] of Object.entries(row)) next.values[inputName][scenarioByName(next, scenarioName)!.id] = value
      }
      return next
    })
  }

  /** Removes the set: unlinks its inputs, clears the block and its names. One undo step. */
  async deleteSet(unitId = this.activeUnitId()): Promise<void> {
    const set = this.requireSet(unitId)
    await this.step(unitId, 'Delete scenario set', () => {
      this.restoreLinks(unitId, set, Object.keys(set.linked))
      const block = this.readBlock(unitId, set)
      if (block) {
        this.clearBlock(unitId, set)
        for (const name of Object.values(BLOCK_NAMES)) this.fWorkbook(unitId).deleteDefinedName(name)
      }
      this.store.set(unitId, set.id, null)
    })
  }

  // ------------------------------------------------------------------ the block

  /**
   * Writes the "Scenario inputs" block: at `at` (a cell, e.g. `Inputs!B2`), or on a new sheet
   * "Scenario Inputs" when not given. With a block already there, moves nothing: rewrites it in place.
   */
  async insertBlock(at?: string, unitId = this.activeUnitId()): Promise<{ sheetId: string; row: number; column: number }> {
    const set = this.requireSet(unitId)
    if (set.block && this.readBlock(unitId, set)) throw new ScenarioError('The scenario inputs block is already in the workbook.')
    return this.step(unitId, 'Insert scenario inputs', () => {
      let sheetId: string
      let row = 0
      let column = 0
      if (at && at.trim()) {
        const cell = parseCellRef(at, this.sheets(unitId), this.access.activeSheetId(unitId))
        if (!cell) throw new ScenarioError(`"${at}" is not a cell.`)
        ;({ sheetId, row, column } = cell)
      } else {
        sheetId = this.access.insertSheet(unitId, 'Scenario Inputs', new Grid(), { widths: [160, 100, 100, 100, 100, 100] })
      }
      const next = { ...set, block: true }
      this.writeBlock(unitId, next, null, { sheetId, row, column })
      this.save(unitId, next)
      return { sheetId, row, column }
    })
  }

  private clearBlock(unitId: string, set: ScenarioSet): void {
    const block = this.readBlock(unitId, set)
    if (!block) return
    const old = blockLayout(set, this.access.sheetName(unitId, block.sheetId), block.row, block.column, '').range
    const cleared: CellMatrix = {}
    for (let r = old.startRow; r <= old.endRow; r++) {
      for (let c = old.startColumn; c <= old.endColumn; c++) (cleared[r] ??= {})[c] = { v: null, f: null, si: null, p: null, s: null } as unknown as ICellData
    }
    this.commands.syncExecuteCommand(SetRangeValuesCommand.id, { unitId, subUnitId: block.sheetId, range: old, value: cleared })
    this.validation(unitId, block.selector, null)
  }

  /**
   * Writes the block for `next`. With `previous`, the block that was there (same place) is
   * replaced; otherwise it goes at `place`. Refuses to overwrite other cells.
   */
  private writeBlock(unitId: string, next: ScenarioSet, previous: ScenarioSet | null, place?: { sheetId: string; row: number; column: number }): void {
    const old = previous ? this.readBlock(unitId, previous) : null
    const where = place ?? (old ? { sheetId: old.sheetId, row: old.row, column: old.column } : null)
    if (!where) return
    const sheetName = this.access.sheetName(unitId, where.sheetId)
    const activeName = next.scenarios.find((s) => s.id === next.active)?.name
      ?? (old?.active && scenarioByName(next, old.active)?.name) ?? next.scenarios[0].name
    const layout = blockLayout(next, sheetName, where.row, where.column, activeName)
    const oldRange = old && previous ? blockLayout(previous, sheetName, old.row, old.column, '').range : null
    const sheet = this.access.sheet(unitId, where.sheetId)
    if (layout.range.endRow >= sheet.getRowCount() || layout.range.endColumn >= sheet.getColumnCount()) throw new ScenarioError('The scenario inputs block does not fit on the sheet there.')
    const inOld = (r: number, c: number) => !!oldRange && r >= oldRange.startRow && r <= oldRange.endRow && c >= oldRange.startColumn && c <= oldRange.endColumn
    for (let r = layout.range.startRow; r <= layout.range.endRow; r++) {
      for (let c = layout.range.startColumn; c <= layout.range.endColumn; c++) {
        if (inOld(r, c)) continue
        const raw = sheet.getCellRaw(r, c)
        if (raw && (valueOfCell(raw) !== null || raw.f || raw.si)) {
          throw new ScenarioError(`The scenario inputs block needs ${quoteSheetName(sheetName)}!${cellName({ row: r, column: c })} and the cells around it to be empty.`)
        }
      }
    }
    // Number formats of the model's inputs carry over to their values and Live cells.
    const cells = this.inputCells(unitId, next)
    const formats = new Map(next.inputs.map((input) => [input.name, cells.get(input.name) ? this.formatOf(unitId, cells.get(input.name)!) : null]))
    const matrix: CellMatrix = {}
    const covered = oldRange
      ? { startRow: Math.min(oldRange.startRow, layout.range.startRow), endRow: Math.max(oldRange.endRow, layout.range.endRow), startColumn: Math.min(oldRange.startColumn, layout.range.startColumn), endColumn: Math.max(oldRange.endColumn, layout.range.endColumn) }
      : layout.range
    for (let r = covered.startRow; r <= covered.endRow; r++) {
      for (let c = covered.startColumn; c <= covered.endColumn; c++) {
        if (inOld(r, c) || (r >= layout.range.startRow && r <= layout.range.endRow && c >= layout.range.startColumn && c <= layout.range.endColumn)) {
          (matrix[r] ??= {})[c] = { v: null, f: null, si: null, p: null, s: null } as unknown as ICellData
        }
      }
    }
    const inputRow = new Map(next.inputs.map((input, i) => [layout.inputColumn.startRow + i, input.name]))
    for (const cell of layout.cells) {
      const isFormula = typeof cell.value === 'string' && cell.value.startsWith('=')
      const data: ICellData = isFormula ? { f: cell.value as string, v: null, si: null } : { ...cellOfValue(cell.value), f: null, si: null }
      const style: IStyleData = { ...(STYLES[cell.style ?? 'label'] ?? {}) }
      const format = (cell.style === 'value' || cell.style === 'live') ? formats.get(inputRow.get(cell.row) ?? '') : null
      if (format) style.n = { pattern: format }
      data.s = style
      ;(matrix[cell.row] ??= {})[cell.column] = data
    }
    this.commands.syncExecuteCommand(SetRangeValuesCommand.id, { unitId, subUnitId: where.sheetId, range: covered, value: matrix })
    const fWorkbook = this.fWorkbook(unitId)
    for (const [key, name] of Object.entries(BLOCK_NAMES) as Array<[keyof typeof BLOCK_NAMES, string]>) {
      const existing = fWorkbook.getDefinedName(name)
      if (existing) existing.setRef(layout.names[key])
      else fWorkbook.insertDefinedName(name, layout.names[key])
    }
    const selector = { sheetId: where.sheetId, ...layout.selector }
    if (old) this.validation(unitId, old.selector, null)
    this.validation(unitId, selector, { sheetId: where.sheetId, row: layout.header.row, startColumn: layout.header.startColumn, endColumn: layout.header.endColumn })
    // Linked inputs point at the Live cells, which move when inputs are added or removed.
    for (const [i, input] of next.inputs.entries()) {
      const at = cells.get(input.name)
      if (!at || !next.linked[input.name]) continue
      this.writeLink(unitId, at, { sheetId: where.sheetId, row: layout.inputColumn.startRow + i, column: layout.liveColumn })
    }
  }

  /** The selector's drop-down (a list from the header row); null removes it. Skipped where data validation is not loaded. */
  private validation(unitId: string, cell: CellRef, header: { sheetId: string; row: number; startColumn: number; endColumn: number } | null): void {
    const api = this.api as unknown as { newDataValidation?: () => { requireValueInRange(range: unknown, multiple?: boolean, dropdown?: boolean): { setOptions(o: object): { build(): unknown } } } }
    const range = this.fWorkbook(unitId).getSheetBySheetId(cell.sheetId)?.getRange(cell.row, cell.column) as unknown as { setDataValidation?: (rule: unknown) => unknown } | undefined
    if (!range?.setDataValidation || !api.newDataValidation) return
    if (!header) {
      range.setDataValidation(null)
      return
    }
    const source = this.fWorkbook(unitId).getSheetBySheetId(header.sheetId)!.getRange(header.row, header.startColumn, 1, header.endColumn - header.startColumn + 1)
    const rule = api.newDataValidation().requireValueInRange(source, false, true).setOptions({
      allowBlank: false, showErrorMessage: true, error: 'Choose one of the scenarios in the list.',
    }).build()
    range.setDataValidation(rule)
  }

  private writeLink(unitId: string, at: CellRef, live: CellRef): void {
    const ref = at.sheetId === live.sheetId ? cellName(live, true) : `${quoteSheetName(this.access.sheetName(unitId, live.sheetId))}!${cellName(live, true)}`
    const current = this.access.raw(unitId, at)
    if (current?.f === `=${ref}`) return
    this.commands.syncExecuteCommand(SetRangeValuesCommand.id, {
      unitId, subUnitId: at.sheetId,
      range: { startRow: at.row, endRow: at.row, startColumn: at.column, endColumn: at.column },
      value: { [at.row]: { [at.column]: { f: `=${ref}`, v: null, si: null } } },
    })
  }

  /** Puts unlinked inputs' cells back to what they held. */
  private restoreLinks(unitId: string, set: ScenarioSet, names: string[]): void {
    const cells = this.inputCells(unitId, set)
    for (const name of names) {
      const link = set.linked[name]
      const at = cells.get(name)
      if (!link || !at) continue
      const base = set.values[name]?.[set.scenarios[0].id]
      const value: ICellData = link.original.f ? { f: link.original.f, v: null, si: null } : { ...cellOfValue(base ?? link.original.v), f: null, si: null }
      this.commands.syncExecuteCommand(SetRangeValuesCommand.id, {
        unitId, subUnitId: at.sheetId,
        range: { startRow: at.row, endRow: at.row, startColumn: at.column, endColumn: at.column },
        value: { [at.row]: { [at.column]: value } },
      })
    }
  }

  /**
   * Points input cells (default: all not yet linked) at their Live cells, so the model follows
   * the selector. Each cell's value becomes the Base scenario's value. One undo step.
   */
  async linkInputs(names?: string[], unitId = this.activeUnitId()): Promise<ScenarioSet> {
    let set = this.requireSet(unitId)
    if (!set.block || !this.readBlock(unitId, set)) {
      await this.insertBlock(undefined, unitId)
      set = this.requireSet(unitId)
    }
    const cells = this.inputCells(unitId, set)
    const wanted = (names?.length ? names : set.inputs.map((i) => i.name)).map((n) => set.inputs.find((i) => i.name.toLowerCase() === n.toLowerCase())?.name ?? n)
    const missing = wanted.filter((n) => !cells.has(n))
    if (missing.length) throw new ScenarioError(`${missing.join(', ')}: the name no longer refers to one cell.`)
    const todo = wanted.filter((n) => !set.linked[n])
    if (!todo.length) throw new ScenarioError('Those inputs are already linked.')
    const block = this.readBlock(unitId, set)!
    for (const name of todo) {
      const at = cells.get(name)!
      if (at.sheetId === block.sheetId && at.row >= block.row && at.column >= block.column && at.row <= block.row + 3 + set.inputs.length && at.column <= block.column + 1 + set.scenarios.length) {
        throw new ScenarioError(`${name} is inside the scenario inputs block; pick the model's own input cell.`)
      }
    }
    const base = set.scenarios[0].id
    return this.change(unitId, 'Link scenario inputs', (next) => {
      for (const name of todo) {
        const at = cells.get(name)!
        const raw = this.access.raw(unitId, at)
        const original = { v: this.scalar(unitId, at), f: typeof raw?.f === 'string' && raw.f ? raw.f : null }
        next.linked[name] = { original }
        if (!original.f) next.values[name][base] = original.v
      }
      return next
    })
  }

  /** Puts linked input cells back to their Base values (or their formula before linking). One undo step. */
  async unlinkInputs(names?: string[], unitId = this.activeUnitId()): Promise<ScenarioSet> {
    const set = this.requireSet(unitId)
    const todo = (names?.length ? names : Object.keys(set.linked)).filter((n) => set.linked[n])
    if (!todo.length) throw new ScenarioError('No inputs are linked.')
    return this.change(unitId, 'Unlink scenario inputs', (next) => {
      for (const name of todo) delete next.linked[name]
      return next
    }, () => this.restoreLinks(unitId, set, todo))
  }

  /** Switches the live scenario: one edit of the selector cell (one undo step). */
  async switchTo(scenario: string, unitId = this.activeUnitId()): Promise<void> {
    const set = this.requireSet(unitId)
    const target = scenarioByName(set, scenario) ?? set.scenarios.find((s) => s.id === scenario)
    if (!target) throw new ScenarioError(`There is no scenario called "${scenario}".`)
    const block = this.readBlock(unitId, set)
    if (!block) throw new ScenarioError('Insert the scenario inputs block first (Scenarios… › Insert block).')
    if (block.active === target.name && set.active === target.id) return
    await this.step(unitId, `Switch scenario to ${target.name}`, () => {
      this.commands.syncExecuteCommand(SetRangeValuesCommand.id, {
        unitId, subUnitId: block.sheetId,
        range: { startRow: block.selector.row, endRow: block.selector.row, startColumn: block.selector.column, endColumn: block.selector.column },
        value: { [block.selector.row]: { [block.selector.column]: { v: target.name, t: 1 } } },
      })
      if (set.active !== target.id) this.save(unitId, { ...this.store.primary(unitId)!, active: target.id })
    })
  }

  // ------------------------------------------------------------------ compare

  /**
   * Each output under each scenario, through the scratch evaluator: nothing in the workbook
   * changes and nothing reaches the undo stack. With the block, the evaluator sets the selector
   * cell (so the Live column and everything linked recalculate); without it, the input cells.
   */
  async compare(outputs: string[], unitId = this.activeUnitId(), scenarioNames?: string[]): Promise<CompareResult> {
    const set = this.requireSet(unitId)
    const resolved = outputs.map((text) => this.resolve(unitId, text))
    if (!resolved.length) throw new ScenarioError('Pick at least one output cell.')
    const scenarios = scenarioNames?.length
      ? scenarioNames.map((name) => {
        const found = scenarioByName(set, name)
        if (!found) throw new ScenarioError(`There is no scenario called "${name}".`)
        return found
      })
      : set.scenarios
    await this.host.settled()
    const evaluator = this.host.evaluator(unitId)
    const block = this.readBlock(unitId, set)
    let run
    const linkedAll = set.inputs.every((input) => set.linked[input.name])
    if (block && linkedAll) {
      run = await evaluator.evaluateBatch([block.selector], scenarios.map((s) => [s.name]), resolved.map((r) => r.cell))
    } else {
      const cells = this.inputCells(unitId, set)
      const inputs = set.inputs.filter((i) => cells.has(i.name))
      run = await evaluator.evaluateBatch(inputs.map((i) => cells.get(i.name)!), scenarios.map((s) => inputs.map((i) => set.values[i.name]?.[s.id] ?? null)), resolved.map((r) => r.cell))
    }
    if (run.cancelled) throw new ScenarioError('The calculation was stopped.')
    return {
      scenarios: scenarios.map((s) => s.name),
      outputs: resolved,
      values: resolved.map((_, o) => scenarios.map((__, s) => run.values[s]?.[o] ?? null)),
    }
  }

  /**
   * Writes the comparison to a new sheet "Scenario Compare"; with `notebook`, also a notebook
   * page showing that table (View › Notebook). One undo step.
   */
  async compareReport(outputs: string[], unitId = this.activeUnitId(), scenarioNames?: string[], options: { notebook?: boolean } = {}): Promise<{ sheetId: string; result: CompareResult; notebookId?: string }> {
    const result = await this.compare(outputs, unitId, scenarioNames)
    const set = this.requireSet(unitId)
    const grid = new Grid()
    const n = result.scenarios.length
    grid.set(0, 0, 'Scenario comparison', { bold: true })
    grid.set(1, 0, `Computed ${stamp(Date.now())} without switching the workbook; values, not formulas. Differences are against ${result.scenarios[0]}.`, { italic: true })
    const top = 3
    grid.set(top, 0, 'Output')
    result.scenarios.forEach((name, j) => grid.set(top, 1 + j, name))
    result.scenarios.slice(1).forEach((name, j) => grid.set(top, 1 + n + j, `${name} vs ${result.scenarios[0]}`))
    result.outputs.forEach((output, i) => {
      const format = this.formatOf(unitId, output.cell) ?? undefined
      grid.set(top + 1 + i, 0, output.label)
      result.values[i].forEach((value, j) => grid.set(top + 1 + i, 1 + j, value, format ? { format } : undefined))
      const base = result.values[i][0]
      result.values[i].slice(1).forEach((value, j) => {
        if (typeof value === 'number' && typeof base === 'number') grid.set(top + 1 + i, 1 + n + j, value - base, format ? { format } : undefined)
        else grid.set(top + 1 + i, 1 + n + j, null)
      })
    })
    grid.table(top, top + result.outputs.length, 0, Math.max(n, 1) + Math.max(n - 1, 0))
    // The inputs behind each scenario, for reference.
    const inputsTop = top + result.outputs.length + 2
    grid.set(inputsTop, 0, 'Inputs', { bold: true })
    grid.set(inputsTop + 1, 0, 'Input')
    result.scenarios.forEach((name, j) => grid.set(inputsTop + 1, 1 + j, name))
    set.inputs.forEach((input, i) => {
      grid.set(inputsTop + 2 + i, 0, input.name)
      result.scenarios.forEach((name, j) => grid.set(inputsTop + 2 + i, 1 + j, set.values[input.name]?.[scenarioByName(set, name)!.id] ?? null))
    })
    grid.table(inputsTop + 1, inputsTop + 1 + set.inputs.length, 0, n)
    let notebookId: string | undefined
    const sheetId = await this.step(unitId, 'Compare scenarios', () => {
      const id = this.access.insertSheet(unitId, 'Scenario Compare', grid, { widths: [220, ...Array.from({ length: 2 * n - 1 }, () => 110)] })
      this.save(unitId, { ...this.store.primary(unitId)!, outputs: outputs.slice(0, 50) })
      if (options.notebook) notebookId = this.compareNotebook(unitId, id, result, top)
      return id
    })
    return { sheetId, result, ...(notebookId ? { notebookId } : {}) }
  }

  /** A notebook page with the comparison table of the report sheet (a live range block). */
  private compareNotebook(unitId: string, sheetId: string, result: CompareResult, top: number): string {
    const sheet = quoteSheetName(this.access.sheetName(unitId, sheetId))
    const n = result.scenarios.length
    const last = `${String.fromCharCode(65 + Math.min(2 * n - 1, 25))}${top + 1 + result.outputs.length}`
    const notebook = newNotebook('Scenario comparison', [
      newBlock('text', { text: `## Scenario comparison\n\nEach output under ${result.scenarios.join(', ')}, calculated without switching the workbook (${stamp(Date.now())}). Differences are against ${result.scenarios[0]}.` } as Partial<Block>),
      newBlock('range', { ref: `${sheet}!A${top + 1}:${last}`, title: 'Outputs by scenario', maxRows: 60 } as Partial<Block>),
    ])
    const params: SetNotebookParams = { unitId, key: notebook.id, notebook }
    if (!this.commands.hasCommand(SET_NOTEBOOK_MUTATION) || !this.commands.syncExecuteCommand(SET_NOTEBOOK_MUTATION, params)) throw new ScenarioError('Notebooks are not available here.')
    this.undoRedo.pushUndoRedo({ unitID: unitId, undoMutations: [{ id: SET_NOTEBOOK_MUTATION, params: { unitId, key: notebook.id, notebook: null } }], redoMutations: [{ id: SET_NOTEBOOK_MUTATION, params }] })
    return notebook.id
  }

  // ------------------------------------------------------------------ tornado

  private tornadoSpecs(unitId: string, request: TornadoRequest, set: ScenarioSet | null): TornadoInputSpec[] {
    const sheetId = this.access.activeSheetId(unitId)
    const percent = request.percent ?? 0.1
    const given = request.inputs?.length ? request.inputs : set ? set.inputs.map((i) => i.name) : []
    if (!given.length) throw new ScenarioError('Pick at least one input cell.')
    if (given.length > MAX_INPUTS) throw new ScenarioError(`At most ${MAX_INPUTS} inputs.`)
    return given.map((item) => {
      const spec = typeof item === 'string' ? { ref: item } : item
      const { cell, label } = this.resolve(unitId, spec.ref, sheetId)
      const mode = spec.mode ?? (spec.low !== undefined && spec.high !== undefined ? 'values' : 'percent')
      return { cell, label, mode, percent: spec.percent ?? percent, low: spec.low, high: spec.high }
    })
  }

  private resolveTornado(unitId: string, specs: TornadoInputSpec[], set: ScenarioSet | null): ResolvedInput[] {
    return specs.map((spec) => {
      const base = this.access.value(unitId, spec.cell)
      try {
        if (spec.mode === 'scenarios') {
          const name = set?.inputs.find((i) => i.name.toLowerCase() === spec.label.toLowerCase())?.name
          const range = set && name ? scenarioRange(set, name) : null
          if (!range) throw new Error(`${spec.label}: the scenarios do not give it two different numbers.`)
          return resolveRange(spec.label, base, range)
        }
        return resolveRange(spec.label, base, spec.mode === 'values' ? { low: spec.low, high: spec.high } : { percent: spec.percent })
      } catch (error) {
        throw new ScenarioError((error as Error).message)
      }
    })
  }

  /**
   * Tornado: the output with each input at its low and at its high (the others at their
   * values now), sorted by swing; a table plus a bar chart centred on the base. Saved so it
   * can be recomputed; a status cell says when inputs have changed since.
   */
  async tornado(request: TornadoRequest, unitId = this.activeUnitId()): Promise<TornadoResult> {
    const set = this.current(unitId)
    const output = this.resolve(unitId, request.output)
    if (!this.access.hasFormula(unitId, output.cell)) throw new ScenarioError('The output cell must contain a formula.')
    const specs = this.tornadoSpecs(unitId, request, set)
    const seen = new Set<string>()
    for (const spec of specs) {
      if (cellKey(spec.cell) === cellKey(output.cell)) throw new ScenarioError('The output cell cannot also be an input.')
      if (seen.has(cellKey(spec.cell))) throw new ScenarioError(`${spec.label} is listed twice.`)
      seen.add(cellKey(spec.cell))
    }
    const computed = await this.computeTornado(unitId, output.cell, specs, set)
    const id = newId('tornado-')
    let at: CellRef
    const result = await this.step(unitId, 'Tornado chart', () => {
      if (request.at?.trim()) {
        const cell = parseCellRef(request.at, this.sheets(unitId), this.access.activeSheetId(unitId))
        if (!cell) throw new ScenarioError(`"${request.at}" is not a cell.`)
        at = cell
      } else {
        const sheetId = this.access.insertSheet(unitId, 'Tornado', new Grid(), { widths: [200, 110, 110, 100, 100, 110, 110, 100] })
        at = { sheetId, row: 0, column: 0 }
      }
      this.writeTornado(unitId, at, output, specs, computed, Date.now(), true)
      const chartIds = this.drawTornado(unitId, at, output.label, computed)
      const saved: SavedTornado = {
        kind: 'tornado', id, output: output.cell, outputLabel: output.label, inputs: specs, at, rows: specs.length, chartId: chartIds[0] ?? null, computedAt: Date.now(),
      }
      this.store.set(unitId, id, saved)
      return { id, sheetId: at.sheetId, base: computed.base, rows: computed.rows, chartId: saved.chartId }
    })
    return result
  }

  private async computeTornado(unitId: string, output: CellRef, specs: TornadoInputSpec[], set: ScenarioSet | null) {
    await this.calculated(unitId, specs.map((spec) => spec.cell))
    const resolved = this.resolveTornado(unitId, specs, set)
    // Inputs left alone get their value spelled out: a linked input is a formula, and the scratch
    // evaluator only holds a formula cell at a trial value when every case gives it one.
    const cases = tornadoCases(resolved).map((row) => row.map((value, j) => value ?? resolved[j].base))
    const run = await this.host.evaluator(unitId).evaluateBatch(specs.map((s) => s.cell), cases, [output])
    if (run.cancelled) throw new ScenarioError('The calculation was stopped.')
    const { base, rows } = tornadoRows(resolved, run.values)
    // Labels are unique per input; keep the cell of each row for the status formula.
    const cellOf = new Map(specs.map((s, j) => [resolved[j].label, s.cell]))
    return { base, rows, cellOf, resolved }
  }

  /**
   * The tornado table at `at`: title, status, base, then per input (largest swing first)
   * Input | Change at low | Change at high | Low | High | Output at low | Output at high | Swing.
   * The first three columns are the chart's source.
   */
  private writeTornado(unitId: string, at: CellRef, output: ResolvedCell, specs: TornadoInputSpec[], computed: Awaited<ReturnType<ScenarioService['computeTornado']>>, when: number, checkSpace: boolean): void {
    const { base, rows, cellOf } = computed
    const outputFormat = this.formatOf(unitId, output.cell)
    const width = 8
    const height = 4 + Math.max(rows.length, specs.length)
    const sheet = this.access.sheet(unitId, at.sheetId)
    if (at.row + height >= sheet.getRowCount() || at.column + width >= sheet.getColumnCount()) throw new ScenarioError('The tornado table does not fit on the sheet there.')
    if (checkSpace && this.access.occupied(unitId, { sheetId: at.sheetId, startRow: at.row, endRow: at.row + height - 1, startColumn: at.column, endColumn: at.column + width - 1 })) {
      throw new ScenarioError('The tornado table needs empty cells there.')
    }
    const matrix: CellMatrix = {}
    const put = (r: number, c: number, data: ICellData) => { (matrix[at.row + r] ??= {})[at.column + c] = data }
    const value = (v: CellValue, format?: string | null, extra: IStyleData = {}): ICellData => {
      const cell: ICellData = typeof v === 'number' && !Number.isFinite(v) ? { v: null, f: '=NA()' } : { ...cellOfValue(v), f: null, si: null }
      const s: IStyleData = { ...extra, ...(format ? { n: { pattern: format } } : {}) }
      if (Object.keys(s).length) cell.s = s
      return cell
    }
    for (let r = 0; r < height; r++) for (let c = 0; c < width; c++) put(r, c, { v: null, f: null, si: null })
    put(0, 0, value(`Tornado: ${output.label}`, null, { bl: 1, fs: 12 }))
    const refOf = (cell: CellRef) => (cell.sheetId === at.sheetId ? cellName(cell, true) : `${quoteSheetName(this.access.sheetName(unitId, cell.sheetId))}!${cellName(cell, true)}`)
    put(1, 0, { f: statusFormula(specs.map((spec) => ({ ref: refOf(spec.cell), value: this.access.value(unitId, spec.cell) })), when), v: null, s: { it: 1, cl: { rgb: '#595959' } } })
    put(2, 0, value('Base value'))
    put(2, 1, value(base, outputFormat, { bl: 1 }))
    const headers = ['Input', 'Change at low', 'Change at high', 'Low', 'High', 'Output at low', 'Output at high', 'Swing']
    headers.forEach((text, c) => put(3, c, value(text, null, { bl: 1, bg: { rgb: '#DDEBF7' } })))
    rows.forEach((row, i) => {
      const r = 4 + i
      const delta = (v: CellValue) => (typeof v === 'number' && typeof base === 'number' ? v - base : Number.NaN)
      const inputFormat = this.formatOf(unitId, cellOf.get(row.label)!)
      put(r, 0, value(row.label))
      put(r, 1, value(delta(row.outputLow), outputFormat))
      put(r, 2, value(delta(row.outputHigh), outputFormat))
      put(r, 3, value(row.low, inputFormat))
      put(r, 4, value(row.high, inputFormat))
      put(r, 5, value(row.outputLow, outputFormat))
      put(r, 6, value(row.outputHigh, outputFormat))
      put(r, 7, value(row.swing, outputFormat))
    })
    this.commands.syncExecuteCommand(SetRangeValuesCommand.id, {
      unitId, subUnitId: at.sheetId,
      range: { startRow: at.row, endRow: at.row + height - 1, startColumn: at.column, endColumn: at.column + width - 1 },
      value: matrix,
    })
  }

  /** The chart: bars of "change at low" and "change at high", overlapped, a line at the base. */
  private drawTornado(unitId: string, at: CellRef, outputLabel: string, computed: { base: CellValue; rows: TornadoRow[] }): string[] {
    const { base, rows } = computed
    const chart: ReportChart = {
      type: 'bar',
      subtype: 'clustered',
      title: `Tornado: ${outputLabel}`,
      range: { startRow: at.row + 3, endRow: at.row + 3 + rows.length, startColumn: at.column, endColumn: at.column + 2 },
      // Under the table, so it is in view with it.
      anchor: { row: at.row + 5 + rows.length, column: at.column },
      width: 560,
      height: Math.max(240, 90 + rows.length * 34),
      yTitle: `Change in ${outputLabel} from the base${typeof base === 'number' ? ` (${Number(base.toPrecision(6))})` : ''}`,
      gapWidth: 40,
      overlap: 100,
      legend: true,
      valueCrossesAt: 0,
      altText: `Tornado chart of ${outputLabel}: for each of ${rows.length} scenario input${rows.length === 1 ? '' : 's'}, the change in ${outputLabel} from the base value${typeof base === 'number' ? ` ${altNumber(base)}` : ''} with the input at its low and at its high.`,
    }
    try {
      return drawReportCharts(this.api, unitId, at.sheetId, [chart])
    } catch {
      // No drawing support (headless): the table is still there.
      return []
    }
  }

  /** "up to date" while the inputs and the output hold what they held when computed. */
  tornadoStatus(id: string, unitId = this.activeUnitId()): 'up to date' | 'out of date' | 'missing' {
    const saved = this.store.get(unitId, id)
    if (!saved || saved.kind !== 'tornado') return 'missing'
    const status = this.access.value(unitId, { sheetId: saved.at.sheetId, row: saved.at.row + 1, column: saved.at.column })
    return typeof status === 'string' && status.startsWith('Up to date') ? 'up to date' : 'out of date'
  }

  /** Recomputes a saved tornado in place (one undo step); the chart reads the new table. */
  async recomputeTornado(id: string, unitId = this.activeUnitId()): Promise<TornadoResult> {
    const saved = this.store.get(unitId, id)
    if (!saved || saved.kind !== 'tornado') throw new ScenarioError('That tornado no longer exists.')
    if (!this.sheets(unitId).some((s) => s.id === saved.at.sheetId)) throw new ScenarioError('The tornado\'s sheet was deleted.')
    const set = this.current(unitId)
    const output = { cell: saved.output, label: saved.outputLabel || this.describe(unitId, saved.output) }
    const computed = await this.computeTornado(unitId, saved.output, saved.inputs, set)
    const when = Date.now()
    await this.step(unitId, 'Recompute tornado', () => {
      this.writeTornado(unitId, saved.at, output, saved.inputs, computed, when, false)
      this.store.set(unitId, id, { ...saved, computedAt: when })
    })
    return { id, sheetId: saved.at.sheetId, base: computed.base, rows: computed.rows, chartId: saved.chartId }
  }

  tornados(unitId = this.activeUnitId()): Array<SavedTornado & { status: ReturnType<ScenarioService['tornadoStatus']>; sheetName: string }> {
    const sheets = this.sheets(unitId)
    return this.store.tornados(unitId).map((t) => ({ ...t, status: this.tornadoStatus(t.id, unitId), sheetName: sheets.find((s) => s.id === t.at.sheetId)?.name ?? '(deleted sheet)' }))
  }

  // ------------------------------------------------------------------ two-way grid

  /**
   * The output for every pair of row-input and column-input values, in the background:
   * the scratch evaluator runs it in chunks (progress, Cancel), the UI stays responsive,
   * and nothing in the workbook changes.
   */
  async computeGrid(request: GridRequest, options: GridOptions = {}, unitId = this.activeUnitId()): Promise<GridResult> {
    const output = this.resolve(unitId, request.output)
    const rowInput = this.resolve(unitId, request.rows.input)
    const columnInput = this.resolve(unitId, request.columns.input)
    if (!this.access.hasFormula(unitId, output.cell)) throw new ScenarioError('The output cell must contain a formula.')
    if (cellKey(rowInput.cell) === cellKey(columnInput.cell)) throw new ScenarioError('Pick two different input cells.')
    if (cellKey(output.cell) === cellKey(rowInput.cell) || cellKey(output.cell) === cellKey(columnInput.cell)) throw new ScenarioError('The output cell cannot also be an input.')
    // Linked inputs are formulas: their values must be calculated before they are read.
    await this.calculated(unitId, [rowInput.cell, columnInput.cell])
    const baseRow = this.access.value(unitId, rowInput.cell)
    const baseColumn = this.access.value(unitId, columnInput.cell)
    let rowValues: number[]
    let columnValues: number[]
    try {
      rowValues = generate(request.rows.generator, typeof baseRow === 'number' ? baseRow : null, rowInput.label)
      columnValues = generate(request.columns.generator, typeof baseColumn === 'number' ? baseColumn : null, columnInput.label)
    } catch (error) {
      throw new ScenarioError((error as Error).message)
    }
    if (rowValues.length > MAX_GRID || columnValues.length > MAX_GRID) throw new ScenarioError(`At most ${MAX_GRID} × ${MAX_GRID} values.`)
    const run = await this.host.evaluator(unitId).evaluateBatch([rowInput.cell, columnInput.cell], gridCases(rowValues, columnValues), [output.cell], options)
    const values: CellValue[][] = []
    for (let r = 0; r * columnValues.length < run.values.length; r++) {
      const row = run.values.slice(r * columnValues.length, (r + 1) * columnValues.length).map((v) => v[0] ?? null)
      if (row.length < columnValues.length) break
      values.push(row)
    }
    return { output, rowInput, columnInput, rowValues, columnValues, values, cancelled: run.cancelled, computedAt: Date.now(), baseRow, baseColumn }
  }

  /**
   * Writes a computed grid: as values with a "computed at" status, or as a live data table
   * (Excel's {=TABLE()}, recalculated by the what-if service). Colour scale over the results.
   * At `at` (top-left), or on a new sheet "Sensitivity Grid". One undo step.
   */
  async writeGrid(result: GridResult, mode: 'values' | 'table', at?: string, unitId = this.activeUnitId()): Promise<{ sheetId: string; range: BlockLayout['range'] }> {
    if (result.cancelled) throw new ScenarioError('The grid was cancelled before it finished; run it again.')
    const rows = result.rowValues.length
    const columns = result.columnValues.length
    return this.step(unitId, mode === 'table' ? 'Sensitivity data table' : 'Sensitivity grid', () => {
      let origin: CellRef
      if (at?.trim()) {
        const cell = parseCellRef(at, this.sheets(unitId), this.access.activeSheetId(unitId))
        if (!cell) throw new ScenarioError(`"${at}" is not a cell.`)
        origin = cell
      } else {
        const sheetId = this.access.insertSheet(unitId, 'Sensitivity Grid', new Grid(), { widths: [180, ...Array.from({ length: Math.min(columns, 50) }, () => 90)] })
        origin = { sheetId, row: 0, column: 0 }
      }
      const sheet = this.access.sheet(unitId, origin.sheetId)
      const top = origin.row + 3
      const left = origin.column
      const range = { startRow: origin.row, endRow: top + rows, startColumn: left, endColumn: left + columns }
      if (range.endRow >= sheet.getRowCount() || range.endColumn >= sheet.getColumnCount()) throw new ScenarioError('The grid does not fit on the sheet there.')
      if (at?.trim() && this.access.occupied(unitId, { sheetId: origin.sheetId, ...range })) throw new ScenarioError('The grid needs empty cells there.')
      const refOf = (cell: CellRef) => (cell.sheetId === origin.sheetId ? cellName(cell, true) : `${quoteSheetName(this.access.sheetName(unitId, cell.sheetId))}!${cellName(cell, true)}`)
      const outputFormat = this.formatOf(unitId, result.output.cell)
      const rowFormat = this.formatOf(unitId, result.rowInput.cell)
      const columnFormat = this.formatOf(unitId, result.columnInput.cell)
      const matrix: CellMatrix = {}
      const put = (r: number, c: number, data: ICellData) => { (matrix[r] ??= {})[c] = data }
      const plain = (v: CellValue, format?: string | null, style: IStyleData = {}): ICellData => {
        const cell: ICellData = { ...cellOfValue(v), f: null, si: null }
        const s: IStyleData = { ...style, ...(format ? { n: { pattern: format } } : {}) }
        if (Object.keys(s).length) cell.s = s
        return cell
      }
      put(origin.row, left, plain(`Sensitivity of ${result.output.label}: ${result.rowInput.label} (rows) × ${result.columnInput.label} (columns)`, null, { bl: 1, fs: 12 }))
      put(origin.row + 1, left, mode === 'table'
        ? plain('Live data table: recalculates when the model changes.', null, { it: 1, cl: { rgb: '#595959' } })
        : { f: statusFormula([{ ref: refOf(result.rowInput.cell), value: result.baseRow }, { ref: refOf(result.columnInput.cell), value: result.baseColumn }], result.computedAt), v: null, s: { it: 1, cl: { rgb: '#595959' } } })
      // Corner: the output (a formula for a live table; its base value otherwise).
      put(top, left, mode === 'table'
        ? { f: `=${refOf(result.output.cell)}`, v: null, si: null, s: { bl: 1, ...(outputFormat ? { n: { pattern: outputFormat } } : {}) } }
        : plain(result.output.label, null, { bl: 1, it: 1 }))
      result.columnValues.forEach((v, c) => put(top, left + 1 + c, plain(v, columnFormat, { bl: 1, bg: { rgb: '#DDEBF7' } })))
      result.rowValues.forEach((v, r) => put(top + 1 + r, left, plain(v, rowFormat, { bl: 1, bg: { rgb: '#DDEBF7' } })))
      if (mode === 'values') {
        result.values.forEach((row, r) => row.forEach((v, c) => put(top + 1 + r, left + 1 + c, typeof v === 'number' && !Number.isFinite(v) ? { f: '=NA()', v: null } : plain(v, outputFormat))))
      }
      this.commands.syncExecuteCommand(SetRangeValuesCommand.id, { unitId, subUnitId: origin.sheetId, range: { startRow: origin.row, endRow: top + rows, startColumn: left, endColumn: left + columns }, value: matrix })
      if (mode === 'table') {
        if (!this.host.createDataTable) throw new ScenarioError('Live data tables are not available here.')
        // Excel's naming: the row input cell takes the values along the top row, the column input cell those down the left.
        this.host.createDataTable(origin.sheetId, {
          range: { startRow: top, endRow: top + rows, startColumn: left, endColumn: left + columns },
          rowInput: result.columnInput.cell,
          columnInput: result.rowInput.cell,
        }, unitId)
      }
      this.colourScale(unitId, origin.sheetId, { startRow: top + 1, endRow: top + rows, startColumn: left + 1, endColumn: left + columns })
      return { sheetId: origin.sheetId, range }
    })
  }

  private colourScale(unitId: string, sheetId: string, range: BlockLayout['range']): void {
    const fSheet = this.fWorkbook(unitId).getSheetBySheetId(sheetId) as unknown as {
      newConditionalFormattingRule?: () => { setColorScale(points: unknown[]): { setRanges(r: unknown[]): { build(): unknown } } }
      addConditionalFormattingRule?: (rule: unknown) => unknown
    } | null
    if (!fSheet?.newConditionalFormattingRule || !fSheet.addConditionalFormattingRule) return
    // The colour-scale builder (not the generic one) is the one with setRanges.
    const rule = fSheet.newConditionalFormattingRule().setColorScale([
      { index: 0, color: COLOR_SCALE[0], value: { type: 'min' } },
      { index: 1, color: COLOR_SCALE[1], value: { type: 'percentile', value: 50 } },
      { index: 2, color: COLOR_SCALE[2], value: { type: 'max' } },
    ]).setRanges([range]).build()
    fSheet.addConditionalFormattingRule(rule)
  }
}

