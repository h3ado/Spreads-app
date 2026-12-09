/**
 * Solver's Answer, Sensitivity and Limits reports in Excel's layout: the
 * header lines, then each table with Cell and Name columns, laid out from
 * column B with titles in column A, as Excel writes them on a new sheet in
 * front of the model's sheet. Pure: report data in, grid out.
 */
import { Grid } from '../toolpak/grid'
import { METHOD_LABELS, type SolverModel } from './model'
import type { LinearSensitivity, NonlinearSensitivity } from './problem'

/** Excel prints this for "no limit". */
export const EXCEL_INFINITY = 1e30

export interface ReportHeader {
  workbookName: string
  sheetName: string
  created: Date
  message: string
  model: SolverModel
  seconds: number
  iterations: number
  subproblems: number
}

export interface ReportCell {
  /** `$B$4`. */
  address: string
  name: string
}

export interface AnswerData {
  objective: ReportCell & { original: number | null; final: number | null }
  variables: Array<ReportCell & { original: number | null; final: number | null; integer: 'Contin' | 'Integer' | 'Binary' | 'AllDiff' }>
  constraints: Array<ReportCell & { value: number | null; formula: string; status: 'Binding' | 'Not Binding'; slack: number | null }>
}

export interface SensitivityData {
  variables: Array<ReportCell & { final: number | null }>
  constraints: Array<ReportCell & { final: number | null; rhs: number | null }>
  sensitivity: LinearSensitivity | NonlinearSensitivity
}

export interface LimitsData {
  objective: ReportCell & { value: number | null }
  variables: Array<ReportCell & { value: number | null; lower: number | null; lowerObjective: number | null; upper: number | null; upperObjective: number | null }>
}

const pad = (n: number) => String(n).padStart(2, '0')

/** Excel's "Report Created" stamp: 12/9/2026 3:04:05 PM. */
export function excelTimestamp(date: Date): string {
  const hours = date.getHours()
  const h12 = hours % 12 === 0 ? 12 : hours % 12
  return `${date.getMonth() + 1}/${date.getDate()}/${date.getFullYear()} ${h12}:${pad(date.getMinutes())}:${pad(date.getSeconds())} ${hours < 12 ? 'AM' : 'PM'}`
}

const limitText = (value: number | null, unit: string) => (value === null ? `${unit} Unlimited` : `${unit} ${value}`)

/** The first lines every report starts with. Returns the next free row. */
function header(grid: Grid, title: string, h: ReportHeader, full: boolean): number {
  grid.set(0, 0, `Microsoft Excel 16.0 ${title} Report`)
  grid.set(1, 0, `Worksheet: [${h.workbookName}]${h.sheetName}`)
  grid.set(2, 0, `Report Created: ${excelTimestamp(h.created)}`)
  if (!full) return 5
  const o = h.model.options
  grid.set(3, 0, `Result: ${h.message}`)
  grid.set(4, 0, 'Solver Engine')
  grid.set(5, 1, `Engine: ${METHOD_LABELS[h.model.method]}`)
  grid.set(6, 1, `Solution Time: ${h.seconds.toFixed(3)} Seconds.`)
  grid.set(7, 1, `Iterations: ${h.iterations} Subproblems: ${h.subproblems}`)
  grid.set(8, 0, 'Solver Options')
  grid.set(9, 1, `${limitText(o.maxTime, 'Max Time')},  ${limitText(o.iterations, 'Iterations')}, Precision ${o.precision}${o.scaling ? ', Use Automatic Scaling' : ''}`)
  let row = 10
  if (h.model.method === 'grg') {
    grid.set(row++, 1, `Convergence ${o.convergence}, Population Size ${o.population}, Random Seed ${o.seed}, Derivatives ${o.derivatives === 'central' ? 'Central' : 'Forward'}${o.multistart ? ', Multistart' : ''}${o.requireBounds ? ', Require Bounds' : ''}`)
  } else if (h.model.method === 'evolutionary') {
    grid.set(row++, 1, `Convergence ${o.convergence}, Population Size ${o.population}, Mutation Rate ${o.mutationRate}, Time w/o Improvement ${o.maxTimeWithoutImprovement} sec${o.requireBounds ? ', Require Bounds' : ''}`)
  }
  grid.set(row++, 1, `${limitText(o.maxSubproblems, 'Max Subproblems')}, ${limitText(o.maxFeasible, 'Max Integer Sols')}, Integer Tolerance ${o.integerOptimality}%${o.ignoreIntegers ? ', Ignore Integer Constraints' : ''}${h.model.nonNegative ? ', Assume NonNegative' : ''}`)
  return row + 2
}

/** A table from column B: header row in italics between lines, a line under the last row. */
function table(grid: Grid, top: number, headers: string[], rows: Array<Array<string | number | null>>, formats: Array<string | undefined> = []): number {
  headers.forEach((text, i) => grid.set(top, 1 + i, text))
  rows.forEach((row, r) => row.forEach((value, i) => {
    const format = formats[i]
    if (typeof value === 'number' && !Number.isFinite(value)) grid.set(top + 1 + r, 1 + i, value > 0 ? EXCEL_INFINITY : -EXCEL_INFINITY)
    else grid.set(top + 1 + r, 1 + i, value, format ? { format } : undefined)
  }))
  grid.table(top, top + Math.max(rows.length, 1), 1, headers.length)
  return top + rows.length + 1
}

/** Two header rows ("Final" / "Value"), as in the Sensitivity and Limits reports. */
function doubleTable(grid: Grid, top: number, first: string[], second: string[], rows: Array<Array<string | number | null>>): number {
  first.forEach((text, i) => grid.set(top, 1 + i, text || null))
  second.forEach((text, i) => grid.set(top + 1, 1 + i, text))
  for (let c = 1; c <= second.length; c++) {
    grid.mark(top, c, { italic: true, top: true })
    grid.mark(top + 1, c, { italic: true, bottom: true })
  }
  rows.forEach((row, r) => row.forEach((value, i) => {
    if (typeof value === 'number' && !Number.isFinite(value)) grid.set(top + 2 + r, 1 + i, value > 0 ? EXCEL_INFINITY : -EXCEL_INFINITY)
    else grid.set(top + 2 + r, 1 + i, value)
  }))
  for (let c = 1; c <= second.length; c++) grid.mark(top + 1 + Math.max(rows.length, 1), c, { bottom: true })
  return top + 2 + rows.length
}

export function answerReport(h: ReportHeader, data: AnswerData): Grid {
  const grid = new Grid()
  let row = header(grid, 'Answer', h, true)
  const goal = h.model.goal === 'max' ? 'Max' : h.model.goal === 'min' ? 'Min' : `Value Of ${h.model.value}`
  grid.set(row++, 0, `Objective Cell (${goal})`)
  row = table(grid, row, ['Cell', 'Name', 'Original Value', 'Final Value'], [[data.objective.address, data.objective.name, data.objective.original, data.objective.final]])
  row += 2
  grid.set(row++, 0, 'Variable Cells')
  row = table(grid, row, ['Cell', 'Name', 'Original Value', 'Final Value', 'Integer'], data.variables.map((v) => [v.address, v.name, v.original, v.final, v.integer]))
  row += 2
  grid.set(row++, 0, 'Constraints')
  table(grid, row, ['Cell', 'Name', 'Cell Value', 'Formula', 'Status', 'Slack'], data.constraints.map((c) => [c.address, c.name, c.value, c.formula, c.status, c.slack]))
  return grid
}

export function sensitivityReport(h: ReportHeader, data: SensitivityData): Grid {
  const grid = new Grid()
  let row = header(grid, 'Sensitivity', h, false)
  const s = data.sensitivity
  grid.set(row++, 0, 'Variable Cells')
  if (s.kind === 'linear') {
    row = doubleTable(grid, row, ['', '', 'Final', 'Reduced', 'Objective', 'Allowable', 'Allowable'], ['Cell', 'Name', 'Value', 'Cost', 'Coefficient', 'Increase', 'Decrease'],
      data.variables.map((v, j) => [v.address, v.name, v.final, s.reducedCost[j], s.objectiveCoefficient[j], s.costIncrease[j], s.costDecrease[j]]))
  } else {
    row = doubleTable(grid, row, ['', '', 'Final', 'Reduced'], ['Cell', 'Name', 'Value', 'Gradient'], data.variables.map((v, j) => [v.address, v.name, v.final, s.reducedGradient[j]]))
  }
  row += 1
  grid.set(row++, 0, 'Constraints')
  if (s.kind === 'linear') {
    doubleTable(grid, row, ['', '', 'Final', 'Shadow', 'Constraint', 'Allowable', 'Allowable'], ['Cell', 'Name', 'Value', 'Price', 'R.H. Side', 'Increase', 'Decrease'],
      data.constraints.map((c, i) => [c.address, c.name, c.final, s.shadowPrice[i], c.rhs, s.rhsIncrease[i], s.rhsDecrease[i]]))
  } else {
    doubleTable(grid, row, ['', '', 'Final', 'Lagrange'], ['Cell', 'Name', 'Value', 'Multiplier'], data.constraints.map((c, i) => [c.address, c.name, c.final, s.lagrangeMultiplier[i]]))
  }
  return grid
}

export function limitsReport(h: ReportHeader, data: LimitsData): Grid {
  const grid = new Grid()
  let row = header(grid, 'Limits', h, false)
  row = doubleTable(grid, row, ['', 'Objective', ''], ['Cell', 'Name', 'Value'], [[data.objective.address, data.objective.name, data.objective.value]])
  row += 2
  doubleTable(grid, row, ['', 'Variable', '', 'Lower', 'Objective', 'Upper', 'Objective'], ['Cell', 'Name', 'Value', 'Limit', 'Result', 'Limit', 'Result'],
    data.variables.map((v) => [v.address, v.name, v.value, v.lower, v.lowerObjective, v.upper, v.upperObjective]))
  return grid
}
