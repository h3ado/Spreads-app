/**
 * Live scenario sets, the pure part: what a set is, how it is read back from a file or a
 * collaborator, the "Scenario inputs" block laid out as cells, and the value generators
 * of the sensitivity grid. No engine, no DOM.
 *
 * A set names its inputs by defined name (an input picked as a cell gets a name when it is
 * added) and holds one column of values per scenario (Base, Bull, Bear, …). Switching is
 * live and non-destructive: the block written on a sheet has the values, a selector cell
 * (named `Scenario_Active`, a drop-down of the scenario names) and a Live column of
 * `=INDEX(values,MATCH(selector,names,0))` formulas; "Link inputs" points each input cell at
 * its Live cell. Changing the selector is then one ordinary cell edit that the engine
 * recalculates — nothing is overwritten, and the file stays a plain Excel workbook.
 *
 * Once the block exists, its cells are the truth for the values (people type into it);
 * the stored values are refreshed from it whenever the set is edited through the app.
 */
import { columnName } from '../../io/a1'
import { quoteSheetName } from '../../whatif/refs'

export const SCENARIOS_RESOURCE = 'SHEET_FIN_SCENARIOS_PLUGIN'
/** Keyed in collaboration by its `finance.` prefix (src/collab/ot/keyed.ts). */
export const SET_SCENARIO_ITEM_MUTATION = 'finance.scenarios.mutation.set'

/** Defined names of the block. The functions SCENARIO() and SCENARIO.VALUE() read through them. */
export const BLOCK_NAMES = {
  active: 'Scenario_Active',
  names: 'Scenario_Names',
  inputs: 'Scenario_Inputs',
  values: 'Scenario_Values',
} as const

export type ScenarioValue = number | string | null

export interface ScenarioDef {
  id: string
  name: string
}

export interface ScenarioInput {
  /** The defined name of the model's input cell. */
  name: string
}

export interface LinkedInput {
  /** What the input cell held before it was pointed at the Live column: restored by Unlink. */
  original: { v: ScenarioValue; f: string | null }
}

export interface ScenarioSet {
  kind: 'set'
  id: string
  name: string
  inputs: ScenarioInput[]
  /** The first is the base case; deltas are measured against it. */
  scenarios: ScenarioDef[]
  /** `values[inputName][scenarioId]`. */
  values: Record<string, Record<string, ScenarioValue>>
  /** Scenario id; with a block, the selector cell is the truth and this follows it. */
  active: string
  /** Whether a "Scenario inputs" block was written (its place is in the defined names). */
  block: boolean
  /** Inputs whose cell now refers to the Live column. */
  linked: Record<string, LinkedInput>
  /** Outputs last compared (defined names or references), offered again. */
  outputs: string[]
}

/** A sheet cell named by sheet id, as saved items keep them. */
export interface SavedCell {
  sheetId: string
  row: number
  column: number
}

export interface TornadoInputSpec {
  cell: SavedCell
  label: string
  /** ± percent of the base, explicit values, or the lowest and highest value across the scenarios. */
  mode: 'percent' | 'values' | 'scenarios'
  percent?: number
  low?: number
  high?: number
}

/** A tornado placed on a sheet, kept so it can be recomputed in place. */
export interface SavedTornado {
  kind: 'tornado'
  id: string
  output: SavedCell
  outputLabel: string
  inputs: TornadoInputSpec[]
  /** Top-left cell of its data table. */
  at: SavedCell
  rows: number
  chartId: string | null
  computedAt: number
}

export type ScenarioItem = ScenarioSet | SavedTornado

export const DEFAULT_SCENARIOS = ['Base', 'Bull', 'Bear'] as const
export const MAX_INPUTS = 60
export const MAX_SCENARIOS = 20
export const MAX_GRID = 50

const isObject = (value: unknown): value is Record<string, unknown> => typeof value === 'object' && value !== null && !Array.isArray(value)
const text = (value: unknown, max = 255): string | null => (typeof value === 'string' && value.length > 0 && value.length <= max ? value : null)
const finite = (value: unknown): number | undefined => (typeof value === 'number' && Number.isFinite(value) ? value : undefined)
const ID = /^[A-Za-z0-9_.-]{1,80}$/

function readValue(value: unknown): ScenarioValue | undefined {
  if (value === null) return null
  if (typeof value === 'number') return Number.isFinite(value) ? value : undefined
  if (typeof value === 'string') return value.length <= 1000 ? value : undefined
  return undefined
}

function readCell(raw: unknown): SavedCell | null {
  if (!isObject(raw)) return null
  const sheetId = text(raw.sheetId, 200)
  const row = raw.row
  const column = raw.column
  if (!sheetId || !Number.isInteger(row) || !Number.isInteger(column) || (row as number) < 0 || (column as number) < 0) return null
  return { sheetId, row: row as number, column: column as number }
}

/** Validates a stored set (from a file, a collaborator or undo); null drops it. */
export function readSet(raw: unknown, id: string): ScenarioSet | null {
  if (!isObject(raw)) return null
  const name = text(raw.name) ?? 'Scenarios'
  const inputs: ScenarioInput[] = []
  const seenInputs = new Set<string>()
  for (const input of Array.isArray(raw.inputs) ? raw.inputs.slice(0, MAX_INPUTS) : []) {
    const inputName = isObject(input) ? text(input.name) : null
    if (!inputName || seenInputs.has(inputName.toLowerCase())) continue
    seenInputs.add(inputName.toLowerCase())
    inputs.push({ name: inputName })
  }
  const scenarios: ScenarioDef[] = []
  const seen = new Set<string>()
  for (const scenario of Array.isArray(raw.scenarios) ? raw.scenarios.slice(0, MAX_SCENARIOS) : []) {
    if (!isObject(scenario)) continue
    const scenarioId = typeof scenario.id === 'string' && ID.test(scenario.id) ? scenario.id : null
    const scenarioName = text(scenario.name, 100)
    if (!scenarioId || !scenarioName || seen.has(scenarioId) || scenarios.some((s) => s.name.toLowerCase() === scenarioName.toLowerCase())) continue
    seen.add(scenarioId)
    scenarios.push({ id: scenarioId, name: scenarioName })
  }
  if (!scenarios.length) return null
  const values: ScenarioSet['values'] = {}
  const rawValues = isObject(raw.values) ? raw.values : {}
  for (const input of inputs) {
    const row = isObject(rawValues[input.name]) ? rawValues[input.name] as Record<string, unknown> : {}
    values[input.name] = {}
    for (const scenario of scenarios) values[input.name][scenario.id] = readValue(row[scenario.id]) ?? null
  }
  const linked: ScenarioSet['linked'] = {}
  if (isObject(raw.linked)) {
    for (const input of inputs) {
      const entry = raw.linked[input.name]
      if (!isObject(entry) || !isObject(entry.original)) continue
      const v = readValue(entry.original.v)
      const f = typeof entry.original.f === 'string' && entry.original.f.length < 8192 ? entry.original.f : null
      linked[input.name] = { original: { v: v ?? null, f } }
    }
  }
  const active = typeof raw.active === 'string' && seen.has(raw.active) ? raw.active : scenarios[0].id
  const outputs = Array.isArray(raw.outputs) ? raw.outputs.filter((o): o is string => typeof o === 'string' && o.length > 0 && o.length <= 300).slice(0, 50) : []
  return { kind: 'set', id, name, inputs, scenarios, values, active, block: raw.block === true, linked, outputs }
}

export function readTornado(raw: unknown, id: string): SavedTornado | null {
  if (!isObject(raw)) return null
  const output = readCell(raw.output)
  const at = readCell(raw.at)
  if (!output || !at) return null
  const inputs: TornadoInputSpec[] = []
  for (const input of Array.isArray(raw.inputs) ? raw.inputs.slice(0, MAX_INPUTS) : []) {
    if (!isObject(input)) continue
    const cell = readCell(input.cell)
    const mode = input.mode === 'values' || input.mode === 'scenarios' ? input.mode : 'percent'
    if (!cell) continue
    inputs.push({ cell, label: text(input.label) ?? '', mode, percent: finite(input.percent), low: finite(input.low), high: finite(input.high) })
  }
  if (!inputs.length) return null
  const rows = Number.isInteger(raw.rows) ? (raw.rows as number) : inputs.length
  return {
    kind: 'tornado', id, output, at, inputs, rows,
    outputLabel: text(raw.outputLabel) ?? '',
    chartId: text(raw.chartId, 200),
    computedAt: finite(raw.computedAt) ?? 0,
  }
}

export function readItem(raw: unknown, id: string): ScenarioItem | null {
  if (!isObject(raw)) return null
  if (raw.kind === 'tornado') return readTornado(raw, id)
  return readSet(raw, id)
}

/** What a remote change counts as a change of definition (always: there is no status part). */
export const itemDefinition = (item: ScenarioItem | null): string => JSON.stringify(item)

let counter = 0
export function newId(prefix: string): string {
  return `${prefix}${Date.now().toString(36)}${(++counter).toString(36)}${Math.random().toString(36).slice(2, 6)}`
}

/** A new set with Base, Bull and Bear, each input's base value given. */
export function newSet(id: string, inputs: Array<{ name: string; value: ScenarioValue }>, scenarioNames: readonly string[] = DEFAULT_SCENARIOS): ScenarioSet {
  const scenarios = scenarioNames.map((name, i) => ({ id: `s${i + 1}`, name }))
  const values: ScenarioSet['values'] = {}
  for (const input of inputs) values[input.name] = Object.fromEntries(scenarios.map((s) => [s.id, input.value]))
  return { kind: 'set', id, name: 'Scenarios', inputs: inputs.map(({ name }) => ({ name })), scenarios, values, active: scenarios[0].id, block: false, linked: {}, outputs: [] }
}

export function scenarioByName(set: ScenarioSet, name: string): ScenarioDef | undefined {
  const lower = name.trim().toLowerCase()
  return set.scenarios.find((s) => s.name.toLowerCase() === lower)
}

/** Why a scenario name cannot be used, or null. */
export function scenarioNameProblem(set: ScenarioSet, name: string, selfId?: string): string | null {
  const trimmed = name.trim()
  if (!trimmed) return 'Enter a scenario name.'
  if (trimmed.length > 100) return 'A scenario name can be at most 100 characters long.'
  if (/^[=+\-@]/.test(trimmed)) return 'A scenario name cannot start with =, +, - or @.'
  if (/^-?\d+([.,]\d+)?%?$/.test(trimmed)) return 'A scenario name cannot be a number (the drop-down would turn it into one).'
  if (/[,"]/.test(trimmed)) return 'A scenario name cannot contain commas or quotes.'
  if (set.scenarios.some((s) => s.id !== selfId && s.name.toLowerCase() === trimmed.toLowerCase())) return `There is already a scenario called "${trimmed}".`
  return null
}

// ------------------------------------------------------------------ the block

export interface BlockCell {
  row: number
  column: number
  /** A formula when it starts with "=". */
  value: ScenarioValue
  style?: 'title' | 'selector' | 'header' | 'label' | 'value' | 'live' | 'note'
}

export interface BlockLayout {
  cells: BlockCell[]
  /** Everything the block covers. */
  range: { startRow: number; endRow: number; startColumn: number; endColumn: number }
  selector: { row: number; column: number }
  /** Header row of scenario names. */
  header: { row: number; startColumn: number; endColumn: number }
  /** Input name column. */
  inputColumn: { column: number; startRow: number; endRow: number }
  liveColumn: number
  /** Refers-to text of each block name, with the sheet. */
  names: Record<keyof typeof BLOCK_NAMES, string>
}

const abs = (row: number, column: number) => `$${columnName(column)}$${row + 1}`

/**
 * The block with its top-left cell at (`row`, `column`) of the sheet called `sheetName`:
 *
 *     Scenario   [Bull ▾]     Choose a scenario: the Live column follows it.
 *
 *     Input      Base   Bull   Bear   Live
 *     Growth     0.05   0.08   0.02   =INDEX($B5:$D5,MATCH($B$1,$B$4:$D$4,0))
 *
 * `values[i][j]` is input i in scenario j; `activeName` goes in the selector.
 */
export function blockLayout(set: ScenarioSet, sheetName: string, row: number, column: number, activeName: string): BlockLayout {
  const n = set.scenarios.length
  const cells: BlockCell[] = []
  const selector = { row, column: column + 1 }
  const headerRow = row + 2
  const first = row + 3
  const live = column + 1 + n
  cells.push({ row, column, value: 'Scenario', style: 'title' })
  cells.push({ row, column: column + 1, value: activeName, style: 'selector' })
  cells.push({ row, column: column + 2, value: 'Choose a scenario: the Live column and the linked inputs follow it.', style: 'note' })
  cells.push({ row: headerRow, column, value: 'Input', style: 'header' })
  set.scenarios.forEach((scenario, j) => cells.push({ row: headerRow, column: column + 1 + j, value: scenario.name, style: 'header' }))
  cells.push({ row: headerRow, column: live, value: 'Live', style: 'header' })
  const headerRef = `${abs(headerRow, column + 1)}:${abs(headerRow, column + n)}`
  set.inputs.forEach((input, i) => {
    const r = first + i
    cells.push({ row: r, column, value: input.name, style: 'label' })
    set.scenarios.forEach((scenario, j) => cells.push({ row: r, column: column + 1 + j, value: set.values[input.name]?.[scenario.id] ?? null, style: 'value' }))
    const rowRef = `$${columnName(column + 1)}${r + 1}:$${columnName(column + n)}${r + 1}`
    cells.push({ row: r, column: live, value: `=INDEX(${rowRef},MATCH(${abs(selector.row, selector.column)},${headerRef},0))`, style: 'live' })
  })
  const last = first + Math.max(set.inputs.length, 1) - 1
  const sheet = quoteSheetName(sheetName)
  return {
    cells,
    range: { startRow: row, endRow: last, startColumn: column, endColumn: Math.max(live, column + 2) },
    selector,
    header: { row: headerRow, startColumn: column + 1, endColumn: column + n },
    inputColumn: { column, startRow: first, endRow: last },
    liveColumn: live,
    names: {
      active: `${sheet}!${abs(selector.row, selector.column)}`,
      names: `${sheet}!${headerRef}`,
      inputs: `${sheet}!${abs(first, column)}:${abs(last, column)}`,
      values: `${sheet}!${abs(first, column + 1)}:${abs(last, column + n)}`,
    },
  }
}

/** The Live cell of input `index` in a block whose top-left cell is (`row`, `column`). */
export function liveCellOf(set: ScenarioSet, row: number, column: number, index: number): { row: number; column: number } {
  return { row: row + 3 + index, column: column + 1 + set.scenarios.length }
}

// ------------------------------------------------------------------ sensitivity grid

export type Generator =
  | { kind: 'list'; values: number[] }
  | { kind: 'steps'; start: number; step: number; count: number }
  /** `count` values evenly from base·(1−percent) to base·(1+percent). */
  | { kind: 'around'; percent: number; count: number }

/** The values a generator gives for an input whose current value is `base`; throws a readable message. */
export function generate(generator: Generator, base: number | null, label: string): number[] {
  let values: number[]
  switch (generator.kind) {
    case 'list':
      values = generator.values
      break
    case 'steps': {
      const { start, step, count } = generator
      if (!Number.isFinite(start) || !Number.isFinite(step)) throw new Error(`${label}: start and step must be numbers.`)
      if (!Number.isInteger(count) || count < 1) throw new Error(`${label}: the count must be a whole number of at least 1.`)
      if (count > MAX_GRID) throw new Error(`${label}: at most ${MAX_GRID} values.`)
      values = Array.from({ length: count }, (_, i) => Number((start + i * step).toPrecision(12)))
      break
    }
    case 'around': {
      const { percent, count } = generator
      if (base === null || !Number.isFinite(base)) throw new Error(`${label}: the input must hold a number to vary it around.`)
      if (!(percent > 0)) throw new Error(`${label}: the percentage must be greater than zero.`)
      if (!Number.isInteger(count) || count < 2) throw new Error(`${label}: the count must be a whole number of at least 2.`)
      if (count > MAX_GRID) throw new Error(`${label}: at most ${MAX_GRID} values.`)
      if (base === 0) throw new Error(`${label}: the base value is 0, so a percentage does nothing. Use start and step instead.`)
      const low = base * (1 - percent)
      const high = base * (1 + percent)
      values = Array.from({ length: count }, (_, i) => Number((low + ((high - low) * i) / (count - 1)).toPrecision(12)))
      break
    }
  }
  if (!values.length) throw new Error(`${label}: give at least one value.`)
  if (values.length > MAX_GRID) throw new Error(`${label}: at most ${MAX_GRID} values.`)
  if (values.some((v) => !Number.isFinite(v))) throw new Error(`${label}: every value must be a number.`)
  return values
}

/** Cases for a two-way grid, row-major: `cases[r * columns + c] = [rowValues[r], columnValues[c]]`. */
export function gridCases(rowValues: number[], columnValues: number[]): number[][] {
  const cases: number[][] = []
  for (const r of rowValues) for (const c of columnValues) cases.push([r, c])
  return cases
}

/** Low and high for a tornado input set to "scenarios": the smallest and largest numeric value across them. */
export function scenarioRange(set: ScenarioSet, inputName: string): { low: number; high: number } | null {
  const numbers = set.scenarios.map((s) => set.values[inputName]?.[s.id]).filter((v): v is number => typeof v === 'number')
  if (numbers.length < 2) return null
  const low = Math.min(...numbers)
  const high = Math.max(...numbers)
  return low === high ? null : { low, high }
}

/** A number written into formula text so it reads back as exactly the same number. */
export function exactNumber(value: number): string {
  return String(value)
}

/** A formula literal for a value: numbers exact, text quoted. */
export function literal(value: ScenarioValue | boolean): string {
  if (value === null) return '""'
  if (typeof value === 'number') return exactNumber(value)
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE'
  return `"${value.replace(/"/g, '""')}"`
}

/** Local date and time, minutes precision: "2026-12-14 21:30". */
export function stamp(ms: number): string {
  const d = new Date(ms)
  const p = (n: number) => String(n).padStart(2, '0')
  return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())} ${p(d.getHours())}:${p(d.getMinutes())}`
}

/**
 * A status formula for a computed report: "Up to date" while every input still holds the
 * value it held when the report was computed, "Out of date" once one changes. Live and plain
 * Excel, so nothing has to be written when inputs change.
 */
export function statusFormula(refs: Array<{ ref: string; value: ScenarioValue | boolean }>, when: number, action = 'Recompute'): string {
  const time = stamp(when)
  const up = `"Up to date (computed ${time})"`
  const out = `"Out of date: inputs changed since ${time}. ${action} to refresh."`
  if (!refs.length) return `=${up}`
  const tests = refs.map(({ ref, value }) => `${ref}=${literal(value)}`)
  return `=IF(IFERROR(AND(${tests.join(',')}),FALSE),${up},${out})`
}
