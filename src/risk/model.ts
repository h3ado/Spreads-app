/**
 * A workbook's Monte Carlo set-up: which cells are uncertain and how, which are
 * the outputs, correlations, trials and seed. Plain JSON in the
 * `SHEET_RISK_PLUGIN` resource. Also: checking a set-up, and drawing the input
 * values of every trial. Pure.
 */
import type { CellRef } from '../whatif/refs'
import { cholesky, correlateUniforms, correlationMatrixProblem, type Matrix } from './correlation'
import { type Distribution, distributionProblem, readDistribution, sample, type Truncation, truncationProblem } from './distributions'
import { createRandom } from './random'
import { type InsertRemove, shiftPoint } from '../util/ref-shift'

export const MODEL_VERSION = 1
export const DEFAULT_TRIALS = 10_000
export const MAX_TRIALS = 1_000_000
/** Rows written to the optional raw-trials sheet at most. */
export const MAX_RAW_ROWS = 100_000

export interface RiskInput {
  id: string
  cell: CellRef
  distribution: Distribution
  truncation?: Truncation
  /** Shown in reports instead of the cell's name. */
  label?: string
  /** Its row, column or sheet was deleted (#REF!): the set-up cannot run until it is fixed. */
  broken?: true
}

export interface RiskOutput {
  id: string
  cell: CellRef
  label?: string
  /** Its row, column or sheet was deleted (#REF!). */
  broken?: true
  /** Report P(output > threshold) and P(output < threshold). */
  threshold?: number | null
}

/** Correlation between two inputs (by id). Pairs not listed are uncorrelated. */
export interface RiskCorrelation {
  a: string
  b: string
  r: number
}

export interface RiskModel {
  version: number
  inputs: RiskInput[]
  outputs: RiskOutput[]
  correlations: RiskCorrelation[]
  trials: number
  /** null: a new seed each run (the one used is reported). */
  seed: number | null
  /** Also write every trial to a sheet (capped at MAX_RAW_ROWS). */
  rawTrials: boolean
}

export const emptyModel = (): RiskModel => ({ version: MODEL_VERSION, inputs: [], outputs: [], correlations: [], trials: DEFAULT_TRIALS, seed: 1, rawTrials: false })

export function isEmptyModel(model: RiskModel): boolean {
  return !model.inputs.length && !model.outputs.length && !model.correlations.length
}

const isIndex = (value: unknown): value is number => Number.isInteger(value) && (value as number) >= 0
const finiteOrNull = (value: unknown): number | null | undefined => (typeof value === 'number' && Number.isFinite(value) ? value : value === null ? null : undefined)

function readCell(value: unknown): CellRef | null {
  const cell = value as Partial<CellRef> | null
  return cell && typeof cell.sheetId === 'string' && isIndex(cell.row) && isIndex(cell.column) ? { sheetId: cell.sheetId, row: cell.row, column: cell.column } : null
}

/** Reads a saved model defensively: anything malformed is dropped rather than breaking the workbook. */
export function readModel(raw: unknown): RiskModel {
  const model = emptyModel()
  const source = raw as Partial<RiskModel> | null
  if (!source || typeof source !== 'object') return model
  for (const item of Array.isArray(source.inputs) ? source.inputs : []) {
    const cell = readCell(item?.cell)
    const distribution = readDistribution(item?.distribution)
    if (!cell || !distribution || typeof item.id !== 'string') continue
    const lower = finiteOrNull(item.truncation?.lower)
    const upper = finiteOrNull(item.truncation?.upper)
    model.inputs.push({
      id: item.id, cell, distribution,
      ...(lower != null || upper != null ? { truncation: { lower: lower ?? null, upper: upper ?? null } } : {}),
      ...(typeof item.label === 'string' && item.label ? { label: item.label } : {}),
      ...(item.broken === true ? { broken: true as const } : {}),
    })
  }
  for (const item of Array.isArray(source.outputs) ? source.outputs : []) {
    const cell = readCell(item?.cell)
    if (!cell || typeof item.id !== 'string') continue
    const threshold = finiteOrNull(item.threshold)
    model.outputs.push({
      id: item.id, cell, ...(typeof item.label === 'string' && item.label ? { label: item.label } : {}), ...(threshold != null ? { threshold } : {}),
      ...(item.broken === true ? { broken: true as const } : {}),
    })
  }
  const ids = new Set(model.inputs.map((input) => input.id))
  for (const item of Array.isArray(source.correlations) ? source.correlations : []) {
    if (item && ids.has(item.a) && ids.has(item.b) && item.a !== item.b && typeof item.r === 'number' && Number.isFinite(item.r)) model.correlations.push({ a: item.a, b: item.b, r: item.r })
  }
  if (isIndex(source.trials) && source.trials > 0) model.trials = Math.min(MAX_TRIALS, source.trials)
  model.seed = source.seed === null ? null : isIndex(source.seed) ? source.seed : model.seed
  model.rawTrials = source.rawTrials === true
  return model
}

/**
 * The set-up after rows or columns are inserted or deleted, or a sheet is deleted: input and
 * output cells move with their cells; one whose row, column or sheet is gone is marked broken
 * (and keeps its last position). Correlations refer to inputs by id, so they need nothing.
 * Returns the same object when nothing changed.
 */
export function shiftModel(model: RiskModel, change: InsertRemove | { kind: 'remove-sheet'; sheetId: string }): RiskModel {
  let changed = false
  const move = <T extends { cell: CellRef; broken?: true }>(item: T): T => {
    if (item.broken || item.cell.sheetId !== change.sheetId) return item
    const cell = change.kind === 'remove-sheet' ? null : shiftPoint(item.cell, item.cell.sheetId, change)
    if (cell === item.cell) return item
    changed = true
    return cell ? { ...item, cell } : { ...item, broken: true as const }
  }
  const inputs = model.inputs.map(move)
  const outputs = model.outputs.map(move)
  return changed ? { ...model, inputs, outputs } : model
}

/** The correlation matrix over the inputs that take part in a correlation, and which inputs those are. */
export function correlationMatrix(model: Pick<RiskModel, 'inputs' | 'correlations'>): { members: number[]; matrix: Matrix } {
  const index = new Map(model.inputs.map((input, i) => [input.id, i]))
  const members = [...new Set(model.correlations.filter((c) => c.r !== 0).flatMap((c) => [index.get(c.a), index.get(c.b)]))].filter((i): i is number => i !== undefined).sort((a, b) => a - b)
  const position = new Map(members.map((i, k) => [i, k]))
  const matrix: Matrix = members.map((_, i) => members.map((__, j) => (i === j ? 1 : 0)))
  for (const { a, b, r } of model.correlations) {
    const i = position.get(index.get(a) ?? -1)
    const j = position.get(index.get(b) ?? -1)
    if (i === undefined || j === undefined) continue
    matrix[i][j] = r
    matrix[j][i] = r
  }
  return { members, matrix }
}

/** Problems with a model, in the words shown to the user; empty when it can run. */
export function modelProblems(model: RiskModel, options: { needsOutputs?: boolean; riskCells?: number } = {}): string[] {
  const problems: string[] = []
  const name = (input: RiskInput, i: number) => input.label || `Input ${i + 1}`
  if (!model.inputs.length && !options.riskCells) problems.push('Add at least one uncertain input (or use RISK.* functions in the model).')
  if (options.needsOutputs !== false && !model.outputs.length) problems.push('Add at least one output cell.')
  model.inputs.forEach((input, i) => {
    if (input.broken) problems.push(`${name(input, i)} refers to a deleted cell (#REF!). Pick its cell again or remove it.`)
  })
  model.outputs.forEach((output, i) => {
    if (output.broken) problems.push(`${output.label || `Output ${i + 1}`} refers to a deleted cell (#REF!). Pick its cell again or remove it.`)
  })
  const seen = new Set<string>()
  model.inputs.forEach((input, i) => {
    if (input.broken) return
    const key = `${input.cell.sheetId}!${input.cell.row},${input.cell.column}`
    if (seen.has(key)) problems.push(`${name(input, i)}: that cell is already an input.`)
    seen.add(key)
    const problem = distributionProblem(input.distribution) ?? truncationProblem(input.distribution, input.truncation)
    if (problem) problems.push(`${name(input, i)}: ${problem}`)
  })
  if (!Number.isInteger(model.trials) || model.trials < 1 || model.trials > MAX_TRIALS) problems.push(`Trials must be a whole number from 1 to ${MAX_TRIALS.toLocaleString('en-US')}.`)
  if (model.seed !== null && (!Number.isInteger(model.seed) || model.seed < 0)) problems.push('The seed must be a whole number of 0 or more.')
  const { matrix } = correlationMatrix(model)
  const matrixProblem = correlationMatrixProblem(matrix)
  if (matrixProblem) problems.push(matrixProblem)
  else {
    try {
      cholesky(matrix)
    } catch (error) {
      problems.push((error as Error).message)
    }
  }
  return problems
}

/**
 * The input values of every trial: `values[j][t]` for input j in trial t. Uniforms come
 * from one seeded stream, trial by trial and input by input, so a seed always gives
 * the same samples; correlated inputs go through the Gaussian copula.
 */
export function drawSamples(model: Pick<RiskModel, 'inputs' | 'correlations'>, trials: number, seed: number): Float64Array[] {
  const random = createRandom(seed)
  const k = model.inputs.length
  const values = model.inputs.map(() => new Float64Array(trials))
  const { members, matrix } = correlationMatrix(model)
  const L = members.length ? cholesky(matrix) : null
  const u = new Array<number>(k)
  const picked = new Array<number>(members.length)
  for (let t = 0; t < trials; t++) {
    for (let j = 0; j < k; j++) {
      let draw = random()
      while (draw === 0) draw = random()
      u[j] = draw
    }
    if (L) {
      for (let m = 0; m < members.length; m++) picked[m] = u[members[m]]
      const correlated = correlateUniforms(L, picked)
      for (let m = 0; m < members.length; m++) u[members[m]] = correlated[m]
    }
    for (let j = 0; j < k; j++) values[j][t] = sample(model.inputs[j].distribution, u[j], model.inputs[j].truncation)
  }
  return values
}
