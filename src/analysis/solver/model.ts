/**
 * The Solver model as the dialog edits it and the workbook stores it: cell
 * references as text (relative to the model's sheet, like Excel's dialog),
 * the goal, constraints, method and options. Also its two Excel forms: the
 * hidden sheet-level defined names Excel's Solver add-in reads and writes
 * (`solver_opt`, `solver_adj`, `solver_lhs1`, ...), and the column of cells
 * "Save Model" writes. Pure functions; no workbook access.
 */

import {
  dropSheetInRefText, hasRefError, type InsertRemove, type RefTextContext, renameSheetInRefText, shiftRefText,
} from '../../util/ref-shift'

export type Relation = '<=' | '=' | '>=' | 'int' | 'bin' | 'dif'
export type Method = 'grg' | 'simplex' | 'evolutionary'
export type Goal = 'max' | 'min' | 'value'

export const RELATIONS: Relation[] = ['<=', '=', '>=', 'int', 'bin', 'dif']
export const METHOD_LABELS: Record<Method, string> = { grg: 'GRG Nonlinear', simplex: 'Simplex LP', evolutionary: 'Evolutionary' }

export interface SolverConstraint {
  /** Cell reference text, e.g. `$D$8:$D$12`. */
  left: string
  relation: Relation
  /** A reference, a number, or (for int/bin/dif) empty. */
  right: string
}

export interface SolverOptions {
  /** Constraint precision. */
  precision: number
  scaling: boolean
  showIterations: boolean
  ignoreIntegers: boolean
  /** Integer optimality, in percent. */
  integerOptimality: number
  /** Seconds; null is unlimited. */
  maxTime: number | null
  /** Iterations; null is unlimited. */
  iterations: number | null
  maxSubproblems: number | null
  maxFeasible: number | null
  /** GRG: relative change in the objective under which it stops. Evolutionary: population spread. */
  convergence: number
  derivatives: 'forward' | 'central'
  multistart: boolean
  /** Multistart and Evolutionary population size. */
  population: number
  /** 0 means a different random sequence every run. */
  seed: number
  requireBounds: boolean
  mutationRate: number
  /** Evolutionary: seconds without improvement before it stops. */
  maxTimeWithoutImprovement: number
}

export interface SolverModel {
  objective: string
  goal: Goal
  /** Target for "Value Of". */
  value: number
  /** Variable cells: references separated by commas. */
  variables: string
  constraints: SolverConstraint[]
  nonNegative: boolean
  method: Method
  options: SolverOptions
}

export const defaultOptions = (): SolverOptions => ({
  precision: 0.000001,
  scaling: true,
  showIterations: false,
  ignoreIntegers: false,
  integerOptimality: 1,
  maxTime: null,
  iterations: null,
  maxSubproblems: null,
  maxFeasible: null,
  convergence: 0.0001,
  derivatives: 'forward',
  multistart: false,
  population: 100,
  seed: 0,
  requireBounds: true,
  mutationRate: 0.075,
  maxTimeWithoutImprovement: 30,
})

export const emptyModel = (): SolverModel => ({
  objective: '',
  goal: 'max',
  value: 0,
  variables: '',
  constraints: [],
  nonNegative: true,
  method: 'grg',
  options: defaultOptions(),
})

/** A stored model read defensively: anything missing or malformed falls back to the default. */
export function readModel(raw: unknown): SolverModel {
  const base = emptyModel()
  if (!raw || typeof raw !== 'object') return base
  const r = raw as Partial<SolverModel>
  const text = (value: unknown, fallback: string) => (typeof value === 'string' ? value : fallback)
  const number = (value: unknown, fallback: number) => (typeof value === 'number' && Number.isFinite(value) ? value : fallback)
  const options: Record<string, unknown> = r.options && typeof r.options === 'object' ? { ...r.options } : {}
  const defaults = defaultOptions() as unknown as Record<string, unknown>
  for (const key of Object.keys(defaults)) {
    const value = options[key]
    const fallback = defaults[key]
    if (fallback === null) options[key] = value === null || (typeof value === 'number' && value > 0) ? value : null
    else if (typeof value !== typeof fallback) options[key] = fallback
  }
  for (const key of ['maxTime', 'iterations', 'maxSubproblems', 'maxFeasible']) {
    if (!(key in options)) options[key] = null
  }
  return {
    objective: text(r.objective, ''),
    goal: r.goal === 'min' || r.goal === 'value' ? r.goal : 'max',
    value: number(r.value, 0),
    variables: text(r.variables, ''),
    constraints: Array.isArray(r.constraints)
      ? r.constraints.filter((c) => c && typeof c.left === 'string' && RELATIONS.includes(c.relation)).map((c) => ({ left: c.left, relation: c.relation, right: typeof c.right === 'string' ? c.right : '' }))
      : [],
    nonNegative: r.nonNegative !== false,
    method: r.method === 'simplex' || r.method === 'evolutionary' ? r.method : 'grg',
    options: options as unknown as SolverOptions,
  }
}

export const isEmptyModel = (model: SolverModel): boolean => !model.objective.trim() && !model.variables.trim() && !model.constraints.length

/** How a constraint reads in the dialog's list and in reports: `$D$8 <= $F$8`, `$B$4 = integer`. */
export function constraintText(c: SolverConstraint): string {
  if (c.relation === 'int') return `${c.left} = integer`
  if (c.relation === 'bin') return `${c.left} = binary`
  if (c.relation === 'dif') return `${c.left} = AllDifferent`
  return `${c.left} ${c.relation} ${c.right}`
}

// ------------------------------------------------ following the sheet's structure

/** Applies `edit` to every reference field of a model; the same object when nothing changes. */
function mapRefs(model: SolverModel, edit: (text: string) => string): SolverModel {
  const objective = edit(model.objective)
  const variables = edit(model.variables)
  let changed = objective !== model.objective || variables !== model.variables
  const constraints = model.constraints.map((c) => {
    const left = edit(c.left)
    const right = c.right && !isNumberText(c.right) ? edit(c.right) : c.right
    if (left === c.left && right === c.right) return c
    changed = true
    return { ...c, left, right }
  })
  return changed ? { ...model, objective, variables, constraints } : model
}

/**
 * A model after rows or columns are inserted or removed: references move with their cells, ranges
 * grow and shrink, and a reference whose cells were all removed becomes `#REF!` (which the dialog
 * shows and Solver refuses to run with). `context.homeSheetId` is the model's own sheet, where its
 * unqualified references are.
 */
export function shiftSolverModel(model: SolverModel, change: InsertRemove, context: RefTextContext): SolverModel {
  return mapRefs(model, (text) => shiftRefText(text, change, context))
}

/** A model after a sheet is renamed: references naming it follow. */
export function renameSheetInModel(model: SolverModel, oldName: string, newName: string): SolverModel {
  return mapRefs(model, (text) => renameSheetInRefText(text, oldName, newName))
}

/** A model after another sheet is deleted: references to it become `#REF!`. */
export function dropSheetInModel(model: SolverModel, sheetName: string): SolverModel {
  return mapRefs(model, (text) => dropSheetInRefText(text, sheetName))
}

/** Which fields of a model hold an invalid reference, in the dialog's words. */
export function brokenFields(model: SolverModel): string[] {
  const fields: string[] = []
  if (hasRefError(model.objective)) fields.push('Set Objective')
  if (hasRefError(model.variables)) fields.push('By Changing Variable Cells')
  model.constraints.forEach((c, i) => {
    if (hasRefError(c.left) || hasRefError(c.right)) fields.push(`constraint ${i + 1} (${constraintText(c)})`)
  })
  return fields
}

// --------------------------------------------------------- Excel defined names

/** Excel's code for "unlimited" in the option names. */
const UNLIMITED = 2147483647
const REL_CODE: Record<Relation, number> = { '<=': 1, '=': 2, '>=': 3, int: 4, bin: 5, dif: 6 }
const CODE_REL: Record<number, Relation> = { 1: '<=', 2: '=', 3: '>=', 4: 'int', 5: 'bin', 6: 'dif' }
const ENGINE: Record<Method, number> = { grg: 1, simplex: 2, evolutionary: 3 }
const RHS_WORD: Partial<Record<Relation, string>> = { int: 'integer', bin: 'binary', dif: 'AllDifferent' }

/** `'My Sheet'!` or `Sheet1!`. */
export function sheetPrefix(sheetName: string): string {
  return /^[A-Za-z_][A-Za-z0-9_.]*$/.test(sheetName) ? `${sheetName}!` : `'${sheetName.replace(/'/g, "''")}'!`
}

/** Qualifies each comma-separated reference with the sheet name (references that already name a sheet are kept). */
function qualify(refs: string, sheetName: string): string {
  return splitRefs(refs).map((ref) => (ref.includes('!') ? ref : `${sheetPrefix(sheetName)}${absolute(ref)}`)).join(',')
}

/** `B4` -> `$B$4`, `B4:C5` -> `$B$4:$C$5`. */
export function absolute(ref: string): string {
  return ref.replace(/\$?([A-Za-z]{1,3})\$?(\d+)/g, (_, column: string, row: string) => `$${column.toUpperCase()}$${row}`)
}

/** Strips this sheet's name from references (`Sheet1!$B$4` -> `$B$4`). */
function unqualify(refs: string, sheetName: string): string {
  const prefixes = [sheetPrefix(sheetName), `${sheetName}!`].map((p) => p.toLowerCase())
  return splitRefs(refs).map((ref) => {
    const lower = ref.toLowerCase()
    const prefix = prefixes.find((p) => lower.startsWith(p))
    return prefix ? ref.slice(prefix.length) : ref
  }).join(',')
}

/** Splits `A1:B2,C3` (commas inside quoted sheet names are kept). */
export function splitRefs(text: string): string[] {
  const parts: string[] = []
  let current = ''
  let quoted = false
  for (const ch of text) {
    if (ch === "'") quoted = !quoted
    if (ch === ',' && !quoted) {
      if (current.trim()) parts.push(current.trim())
      current = ''
    } else current += ch
  }
  if (current.trim()) parts.push(current.trim())
  return parts
}

const isNumberText = (text: string) => /^[-+]?(\d+\.?\d*|\.\d+)([eE][-+]?\d+)?$/.test(text.trim())

export interface NamedValue {
  name: string
  /** Formula text without "=", as stored in workbook.xml. */
  formula: string
}

/** The hidden names Excel's Solver stores on a sheet for this model. */
export function modelToNames(model: SolverModel, sheetName: string): NamedValue[] {
  const o = model.options
  const limit = (value: number | null) => String(value ?? UNLIMITED)
  const names: NamedValue[] = []
  const put = (name: string, formula: string) => names.push({ name: `solver_${name}`, formula })
  if (model.objective.trim()) put('opt', qualify(model.objective, sheetName))
  put('typ', String(model.goal === 'max' ? 1 : model.goal === 'min' ? 2 : 3))
  put('val', String(model.value))
  if (model.variables.trim()) put('adj', qualify(model.variables, sheetName))
  put('num', String(model.constraints.length))
  model.constraints.forEach((c, i) => {
    put(`lhs${i + 1}`, qualify(c.left, sheetName))
    put(`rel${i + 1}`, String(REL_CODE[c.relation]))
    const word = RHS_WORD[c.relation]
    const right = c.right.trim().replace(/^=/, '')
    put(`rhs${i + 1}`, word ? `"${word}"` : isNumberText(right) ? String(Number(right)) : /^\$?[A-Za-z]{1,3}\$?\d+(:\$?[A-Za-z]{1,3}\$?\d+)?$/.test(right) ? qualify(right, sheetName) : right)
  })
  put('eng', String(ENGINE[model.method]))
  put('lin', model.method === 'simplex' ? '1' : '2')
  put('neg', model.nonNegative ? '1' : '2')
  put('pre', String(o.precision))
  put('scl', o.scaling ? '1' : '2')
  put('sho', o.showIterations ? '1' : '2')
  put('rlx', o.ignoreIntegers ? '1' : '2')
  put('tol', String(o.integerOptimality / 100))
  put('tim', limit(o.maxTime))
  put('itr', limit(o.iterations))
  put('nod', limit(o.maxSubproblems))
  put('mip', limit(o.maxFeasible))
  put('cvg', String(o.convergence))
  put('drv', o.derivatives === 'central' ? '2' : '1')
  put('est', '1')
  put('nwt', '1')
  put('msl', o.multistart ? '1' : '2')
  put('ssz', String(o.population))
  put('rsd', String(o.seed))
  put('rbv', o.requireBounds ? '1' : '2')
  put('mrt', String(o.mutationRate))
  put('mni', String(o.maxTimeWithoutImprovement))
  put('ver', '3')
  return names
}

/**
 * The model in a sheet's `solver_*` names (keys without the prefix, any case), or null when there
 * is no objective or variable cells among them.
 */
export function namesToModel(raw: Record<string, string>, sheetName: string): SolverModel | null {
  const get = (key: string) => {
    const found = Object.entries(raw).find(([name]) => name.toLowerCase() === key)
    return found ? found[1].replace(/^=/, '').trim() : undefined
  }
  const num = (key: string) => {
    const text = get(key)
    return text !== undefined && isNumberText(text) ? Number(text) : undefined
  }
  const limit = (key: string): number | null => {
    const value = num(key)
    return value === undefined || value >= UNLIMITED || value <= 0 ? null : value
  }
  const objective = get('opt')
  const variables = get('adj')
  if (!objective && !variables) return null
  const model = emptyModel()
  model.objective = objective ? unqualify(objective, sheetName) : ''
  model.variables = variables ? unqualify(variables, sheetName) : ''
  const typ = num('typ')
  model.goal = typ === 2 ? 'min' : typ === 3 ? 'value' : 'max'
  model.value = num('val') ?? 0
  const count = num('num') ?? 0
  for (let i = 1; i <= count; i++) {
    const left = get(`lhs${i}`)
    const relation = CODE_REL[num(`rel${i}`) ?? 0]
    if (!left || !relation) continue
    let right = get(`rhs${i}`) ?? ''
    if (RHS_WORD[relation]) right = ''
    else right = isNumberText(right) ? right : unqualify(right.replace(/^"(.*)"$/, '$1'), sheetName)
    model.constraints.push({ left: unqualify(left, sheetName), relation, right })
  }
  const engine = num('eng')
  model.method = engine === 2 ? 'simplex' : engine === 3 ? 'evolutionary' : num('lin') === 1 && engine === undefined ? 'simplex' : 'grg'
  model.nonNegative = num('neg') !== 2
  const o = model.options
  o.precision = num('pre') ?? o.precision
  o.scaling = num('scl') !== 2
  o.showIterations = num('sho') === 1
  o.ignoreIntegers = num('rlx') === 1
  const tol = num('tol')
  if (tol !== undefined) o.integerOptimality = tol * 100
  o.maxTime = limit('tim')
  o.iterations = limit('itr')
  o.maxSubproblems = limit('nod')
  o.maxFeasible = limit('mip')
  o.convergence = num('cvg') ?? o.convergence
  o.derivatives = num('drv') === 2 ? 'central' : 'forward'
  o.multistart = num('msl') === 1
  o.population = num('ssz') ?? o.population
  o.seed = num('rsd') ?? o.seed
  o.requireBounds = num('rbv') !== 2
  o.mutationRate = num('mrt') ?? o.mutationRate
  o.maxTimeWithoutImprovement = num('mni') ?? o.maxTimeWithoutImprovement
  return model
}

// ------------------------------------------------------ Save Model / Load Model

/** Number of cells "Save Model" writes: objective, variables, constraints, then the options. */
export const OPTION_CELLS = 20

/**
 * The column of formulas and values "Save Model" writes, top to bottom. Formulas follow Excel's
 * (`=MAX($D$6)`, `=COUNT($B$4:$C$4)`, one per constraint); constraints over ranges are wrapped in
 * AND() so they stay in one cell instead of spilling, and the options are plain numbers, one per cell.
 */
export function savedModelCells(model: SolverModel): Array<string | number | boolean> {
  const objective = absolute(model.objective.trim())
  const cells: Array<string | number | boolean> = []
  cells.push(model.goal === 'max' ? `=MAX(${objective})` : model.goal === 'min' ? `=MIN(${objective})` : `=${objective}=${model.value}`)
  cells.push(`=COUNT(${splitRefs(model.variables).map(absolute).join(',')})`)
  for (const c of model.constraints) {
    const left = absolute(c.left.trim())
    if (c.relation === 'int') cells.push(`=AND(${left}=INT(${left}))`)
    else if (c.relation === 'bin') cells.push(`=AND(OR(${left}=0,${left}=1))`)
    else if (c.relation === 'dif') cells.push(`=AND(${left}<>"AllDifferent")`)
    else {
      const right = c.right.trim().replace(/^=/, '')
      cells.push(`=AND(${left}${c.relation}${isNumberText(right) ? right : absolute(right)})`)
    }
  }
  const o = model.options
  cells.push(
    o.maxTime ?? UNLIMITED, o.iterations ?? UNLIMITED, o.precision, o.integerOptimality / 100, model.method === 'simplex',
    o.showIterations, o.scaling, 1, o.derivatives === 'central' ? 2 : 1, 1, o.convergence, model.nonNegative,
    ENGINE[model.method], o.population, o.seed, o.mutationRate, o.maxTimeWithoutImprovement, o.multistart, o.requireBounds,
    o.maxSubproblems ?? UNLIMITED,
  )
  return cells
}

/**
 * Reads a model saved by `savedModelCells` (or Excel's own Save Model, whose formulas have the same
 * first two cells and one comparison per constraint). `formulas[i]` is the formula of cell i, or
 * null for a value; `values[i]` its value. Returns null when the first cells are not a model.
 */
export function readSavedModel(formulas: Array<string | null>, values: Array<string | number | boolean | null>): SolverModel | null {
  const model = emptyModel()
  const first = formulas[0]?.replace(/^=/, '').trim() ?? ''
  const max = /^MAX\((.+)\)$/i.exec(first)
  const min = /^MIN\((.+)\)$/i.exec(first)
  const valueOf = /^(\$?[A-Za-z]{1,3}\$?\d+)=(.+)$/.exec(first)
  if (max) [model.goal, model.objective] = ['max', max[1]]
  else if (min) [model.goal, model.objective] = ['min', min[1]]
  else if (valueOf) [model.goal, model.objective, model.value] = ['value', valueOf[1], Number(valueOf[2])]
  else return null
  const count = /^COUNT\((.+)\)$/i.exec(formulas[1]?.replace(/^=/, '').trim() ?? '')
  if (!count) return null
  model.variables = count[1]
  let i = 2
  for (; i < formulas.length; i++) {
    const formula = formulas[i]
    if (!formula) break
    let body = formula.replace(/^=/, '').trim()
    const wrapped = /^AND\((.*)\)$/i.exec(body)
    if (wrapped) body = wrapped[1]
    let m: RegExpExecArray | null
    if ((m = /^(.+)=INT\((.+)\)$/i.exec(body))) model.constraints.push({ left: m[1], relation: 'int', right: '' })
    else if ((m = /^OR\((.+)=0,.+=1\)$/i.exec(body))) model.constraints.push({ left: m[1], relation: 'bin', right: '' })
    else if ((m = /^(.+)<>"AllDifferent"$/i.exec(body))) model.constraints.push({ left: m[1], relation: 'dif', right: '' })
    else if ((m = /^(.+?)(<=|>=|=)(.+)$/.exec(body))) model.constraints.push({ left: m[1], relation: m[2] as Relation, right: m[3] })
    else return null
  }
  const option = (k: number) => values[i + k]
  const numeric = (k: number, fallback: number) => (typeof option(k) === 'number' ? (option(k) as number) : fallback)
  const flag = (k: number, fallback: boolean) => (typeof option(k) === 'boolean' ? (option(k) as boolean) : typeof option(k) === 'number' ? option(k) !== 0 : fallback)
  const o = model.options
  const limit = (value: number): number | null => (value >= UNLIMITED || value <= 0 ? null : value)
  if (values.length > i) {
    o.maxTime = limit(numeric(0, UNLIMITED))
    o.iterations = limit(numeric(1, UNLIMITED))
    o.precision = numeric(2, o.precision)
    o.integerOptimality = numeric(3, o.integerOptimality / 100) * 100
    const linear = flag(4, false)
    o.showIterations = flag(5, false)
    o.scaling = flag(6, true)
    o.derivatives = numeric(8, 1) === 2 ? 'central' : 'forward'
    o.convergence = numeric(10, o.convergence)
    model.nonNegative = flag(11, true)
    const engine = numeric(12, linear ? 2 : 1)
    model.method = engine === 2 ? 'simplex' : engine === 3 ? 'evolutionary' : 'grg'
    o.population = numeric(13, o.population)
    o.seed = numeric(14, o.seed)
    o.mutationRate = numeric(15, o.mutationRate)
    o.maxTimeWithoutImprovement = numeric(16, o.maxTimeWithoutImprovement)
    o.multistart = flag(17, false)
    o.requireBounds = flag(18, true)
    o.maxSubproblems = limit(numeric(19, UNLIMITED))
  }
  return model
}
