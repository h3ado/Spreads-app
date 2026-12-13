/**
 * The assistant's query tools (create_query, add_query_steps, load_query): proposals
 * over src/query's controller, like the other write tools. Preparing one checks its
 * input, builds the query it would save and runs it (DuckDB) so the user sees the
 * resulting columns and row count before approving; a step that cannot run is refused
 * with the reason, for Claude to correct. Applying saves through the controller and,
 * for a load, refreshes the query into its destination: every part is an undoable
 * Univer mutation, so the whole proposal stays one undo step (src/ai/tools/write.ts).
 *
 * Queries are named, not referred to by id, so a query created earlier in the same
 * turn can be extended or loaded by the next call.
 */
import type { CompiledQuery } from '../../query/compile'
import { describeStep } from '../../query/describe'
import { type Query, type QueryDestination, type QuerySource, readStepBody, newStepId, type Step, STEP_TYPES } from '../../query/model'
import type { ToolContext } from '../tools/read'
import type { Change } from '../tools/write'
import { a1, activeWorkbook, resolveRange, ToolError } from '../tools/workbook'

type Input = Record<string, unknown>

/** The parts of src/query's controller the tools use. */
export interface QueryApi {
  list(): Query[]
  get(id: string): Query | null
  draft(source: QuerySource, name?: string): Query
  save(query: Query): string | null
  compile(query: Query, options?: { fresh?: boolean }): Promise<CompiledQuery>
  preview(query: Query, at?: number, options?: { fresh?: boolean; limit?: number }): Promise<{ columns: Array<{ name: string }>; rows: unknown[][]; error: string | null; compiled: CompiledQuery }>
  count(compiled: CompiledQuery, at: number): Promise<number | null>
  refresh(id: string, options?: { interactive?: boolean; sources?: boolean; dependents?: boolean }): Promise<boolean>
  dataTables(): Promise<Array<{ id: string; name: string }>>
  forgetSources(unitId?: string | null): void
}

export const QUERY_TOOLS = ['create_query', 'add_query_steps', 'load_query'] as const
export type QueryToolName = typeof QUERY_TOOLS[number]

export function isQueryTool(name: string): name is QueryToolName {
  return (QUERY_TOOLS as readonly string[]).includes(name)
}

/** What a prepared query change will do, kept on the change for applying. */
interface QueryPlan {
  /** The query as it will be saved (create/add), or as it is (load). */
  query: Query
  /** Whether the query is new (created by this change). */
  created: boolean
  /** load_query: where the result goes. */
  load?: { kind: 'new_sheet'; sheetName: string } | { kind: 'cell'; sheetId: string; row: number; column: number } | { kind: 'data_table'; table: string } | { kind: 'connection_only' }
}

const plans = new WeakMap<Change, QueryPlan>()

function api(ctx: ToolContext): QueryApi {
  const queries = ctx.features?.queries?.()
  if (!queries) throw new ToolError('Queries are not available here.')
  return queries
}

const nameKey = (name: string) => name.trim().toLowerCase()

/** The latest version of a query by name: one prepared earlier in this turn wins over the saved one. */
function findQuery(ctx: ToolContext, name: unknown, batch: readonly Change[]): { query: Query; created: boolean } {
  if (typeof name !== 'string' || !name.trim()) throw new ToolError('Give the query\'s name.')
  for (let i = batch.length - 1; i >= 0; i--) {
    const plan = plans.get(batch[i])
    if (plan && nameKey(plan.query.name) === nameKey(name)) return { query: plan.query, created: plan.created }
  }
  const saved = api(ctx).list().find((q) => nameKey(q.name) === nameKey(name))
  if (!saved) {
    const names = api(ctx).list().map((q) => `"${q.name}"`)
    throw new ToolError(`There is no query named "${name}".${names.length ? ` Queries: ${names.join(', ')}.` : ' Create it with create_query first.'}`)
  }
  return { query: structuredClone(saved), created: false }
}

/** Steps from the model's input, checked; query names in merge/append become ids. */
function readSteps(ctx: ToolContext, raw: unknown, batch: readonly Change[]): Step[] {
  if (raw === undefined) return []
  if (!Array.isArray(raw)) throw new ToolError('steps must be a list.')
  if (raw.length > 50) throw new ToolError('At most 50 steps per call.')
  return raw.map((item, i) => {
    if (typeof item !== 'object' || item === null || Array.isArray(item)) throw new ToolError(`steps[${i}] must be an object with a "type".`)
    const record = { ...(item as Input) }
    if (record.type === 'merge' && typeof record.query === 'string') record.queryId = findQuery(ctx, record.query, batch).query.id
    if (record.type === 'append' && Array.isArray(record.queries)) record.queryIds = record.queries.map((name) => findQuery(ctx, name, batch).query.id)
    const body = readStepBody(record)
    if (!body) throw new ToolError(`steps[${i}]: "${String(record.type)}" is not a step type (${STEP_TYPES.join(', ')}), or a required field is missing.`)
    return { ...body, id: newStepId() } as Step
  })
}

function sourceOf(ctx: ToolContext, input: Input): QuerySource | { table: string } {
  const given = ['source_range', 'source_query', 'source_table'].filter((key) => typeof input[key] === 'string' && (input[key] as string).trim())
  if (given.length !== 1) throw new ToolError('Give exactly one of source_range, source_query and source_table.')
  if (typeof input.source_range === 'string' && input.source_range.trim()) {
    const { sheet, range } = resolveRange(ctx.univerAPI, input.source_range)
    if (range.endRow <= range.startRow) throw new ToolError('The source needs a header row and at least one row of data.')
    return { kind: 'range', sheetId: sheet.getSheetId(), area: { row: range.startRow, column: range.startColumn, rows: range.endRow - range.startRow + 1, columns: range.endColumn - range.startColumn + 1 } }
  }
  if (typeof input.source_query === 'string' && input.source_query.trim()) {
    const saved = api(ctx).list().find((q) => nameKey(q.name) === nameKey(String(input.source_query)))
    if (!saved) throw new ToolError(`There is no saved query named "${input.source_query}".`)
    return { kind: 'query', queryId: saved.id }
  }
  return { table: String(input.source_table) }
}

function sheetNameProblem(name: string, taken: string[]): string | null {
  if (!name.trim() || name.length > 31 || /[\\/?*[\]:]/.test(name)) return 'Sheet names need 1-31 characters and none of \\ / ? * [ ] :'
  if (taken.includes(name.trim().toLowerCase())) return `A sheet named "${name}" already exists.`
  return null
}

/** Checks a query tool call and describes it (synchronous part; the run happens in previewQueryChange). */
export function prepareQueryChange(ctx: ToolContext, id: string, tool: QueryToolName, input: Input, batch: readonly Change[] = []): Change {
  const queries = api(ctx)
  const change: Change = { id, tool, input, summary: '', lines: [], cells: null, targets: [], preview: [] }
  if (tool === 'create_query') {
    const name = typeof input.name === 'string' ? input.name.trim() : ''
    if (!name || name.length > 100) throw new ToolError('Give the query a name (up to 100 characters).')
    const taken = [...queries.list().map((q) => q.name), ...batch.map((c) => plans.get(c)?.query.name ?? '')]
    if (taken.some((t) => nameKey(t) === nameKey(name))) throw new ToolError(`There is already a query named "${name}".`)
    const source = sourceOf(ctx, input)
    const steps = readSteps(ctx, input.steps, batch)
    // A data table is looked up by name when the query runs (previewQueryChange): its id is not known yet.
    const draft = queries.draft('table' in source ? { kind: 'data-table', tableId: source.table } : source, name)
    draft.name = name
    draft.steps = steps
    plans.set(change, { query: draft, created: true })
    change.summary = `Create the query "${name}" (${steps.length} step${steps.length === 1 ? '' : 's'})`
    change.lines = [`Source: ${describeSource(ctx, input)}`, ...steps.map((s, i) => `${i + 1}. ${describeStep(s, (qid) => queries.get(qid)?.name ?? qid)}`)]
    if (source && !('table' in source) && source.kind === 'range') change.targets = [{ sheetId: source.sheetId, startRow: source.area.row, endRow: source.area.row + source.area.rows - 1, startColumn: source.area.column, endColumn: source.area.column + source.area.columns - 1 }]
    return change
  }
  if (tool === 'add_query_steps') {
    const { query, created } = findQuery(ctx, input.query, batch)
    const steps = readSteps(ctx, input.steps, batch)
    if (!steps.length) throw new ToolError('Give at least one step.')
    const next = { ...query, steps: [...query.steps, ...steps] }
    plans.set(change, { query: next, created })
    change.summary = `Add ${steps.length} step${steps.length === 1 ? '' : 's'} to the query "${query.name}"`
    change.lines = steps.map((s, i) => `${query.steps.length + i + 1}. ${describeStep(s, (qid) => queries.get(qid)?.name ?? qid)}`)
    return change
  }
  // load_query
  const { query, created } = findQuery(ctx, input.query, batch)
  const workbook = activeWorkbook(ctx.univerAPI)
  let load: QueryPlan['load']
  let where: string
  switch (input.destination) {
    case 'new_sheet': {
      const sheetName = (typeof input.sheet_name === 'string' && input.sheet_name.trim() ? input.sheet_name : query.name).trim().slice(0, 31)
      const taken = [...workbook.getSheets().map((s) => s.getSheetName().toLowerCase()), ...batch.flatMap((c) => {
        const plan = plans.get(c)
        return plan?.load?.kind === 'new_sheet' ? [plan.load.sheetName.toLowerCase()] : []
      })]
      const problem = sheetNameProblem(sheetName, taken)
      if (problem) throw new ToolError(problem)
      load = { kind: 'new_sheet', sheetName }
      where = `a new sheet "${sheetName}"`
      break
    }
    case 'cell': {
      if (typeof input.cell !== 'string') throw new ToolError('Give the cell to load at, e.g. "Report!A1".')
      const { sheet, range } = resolveRange(ctx.univerAPI, input.cell)
      load = { kind: 'cell', sheetId: sheet.getSheetId(), row: range.startRow, column: range.startColumn }
      where = a1(sheet, { ...range, endRow: range.startRow, endColumn: range.startColumn })
      change.targets = [{ sheetId: sheet.getSheetId(), startRow: range.startRow, endRow: range.startRow, startColumn: range.startColumn, endColumn: range.startColumn }]
      break
    }
    case 'data_table': {
      const table = typeof input.table_name === 'string' ? input.table_name.trim() : ''
      if (!/^[A-Za-z_][A-Za-z0-9_]{0,62}$/.test(table)) throw new ToolError('table_name uses letters, digits and _ and starts with a letter.')
      load = { kind: 'data_table', table }
      where = `the data table "${table}"`
      break
    }
    case 'connection_only':
      load = { kind: 'connection_only' }
      where = 'nowhere (connection only)'
      break
    default:
      throw new ToolError('destination must be new_sheet, cell, data_table or connection_only.')
  }
  plans.set(change, { query, created, load })
  change.summary = `Load the query "${query.name}" into ${where}`
  return change
}

function describeSource(ctx: ToolContext, input: Input): string {
  if (typeof input.source_range === 'string' && input.source_range.trim()) {
    const { sheet, range } = resolveRange(ctx.univerAPI, input.source_range)
    return a1(sheet, range)
  }
  if (typeof input.source_query === 'string' && input.source_query.trim()) return `query "${input.source_query}"`
  return `data table "${input.source_table}"`
}

/** Resolves a data table source by name (async: the data feature may start here). */
async function resolveTable(queries: QueryApi, query: Query): Promise<void> {
  if (query.source.kind !== 'data-table') return
  const wanted = query.source.tableId
  const tables = await queries.dataTables()
  const table = tables.find((t) => t.id === wanted) ?? tables.find((t) => nameKey(t.name) === nameKey(wanted))
  if (!table) throw new ToolError(`There is no data table named "${wanted}".${tables.length ? ` Data tables: ${tables.map((t) => t.name).join(', ')}.` : ''}`)
  query.source = { kind: 'data-table', tableId: table.id }
}

/**
 * Runs the query the change would save, before the user decides: its columns and row
 * count join the proposal's lines. Throws ToolError when it cannot run, so nothing is proposed.
 */
export async function previewQueryChange(ctx: ToolContext, change: Change): Promise<void> {
  const plan = plans.get(change)
  if (!plan) return
  const queries = api(ctx)
  await resolveTable(queries, plan.query)
  queries.forgetSources()
  const at = plan.query.steps.length - 1
  const preview = await queries.preview(plan.query, at, { limit: 5 })
  if (preview.error) throw new ToolError(`The query cannot run: ${preview.error}`)
  const rows = await queries.count(preview.compiled, at)
  const columns = preview.columns.map((c) => c.name)
  change.lines.push(`Result: ${rows ?? '?'} row${rows === 1 ? '' : 's'} × ${columns.length} column${columns.length === 1 ? '' : 's'} (${columns.slice(0, 12).join(', ')}${columns.length > 12 ? ', …' : ''})`)
  ;(change as Change & { queryResult?: unknown }).queryResult = { rows, columns, first_rows: preview.rows.slice(0, 3) }
}

/** What Claude reads back after a query change was applied. */
export function queryResultOf(change: Change): Record<string, unknown> | null {
  return ((change as Change & { queryResult?: Record<string, unknown> }).queryResult) ?? null
}

/** Applies an approved query change. Runs inside the proposal's undo group. */
export async function applyQueryChange(ctx: ToolContext, change: Change): Promise<string | void> {
  const plan = plans.get(change)
  if (!plan) throw new ToolError('This change was not prepared.')
  const queries = api(ctx)
  if (change.tool === 'create_query' || change.tool === 'add_query_steps') {
    const error = queries.save(plan.query)
    if (error) throw new ToolError(error)
    return
  }
  const current = queries.get(plan.query.id)
  if (!current) throw new ToolError(`The query "${plan.query.name}" no longer exists.`)
  const load = plan.load!
  let destination: QueryDestination
  if (load.kind === 'new_sheet') {
    const workbook = activeWorkbook(ctx.univerAPI)
    const active = workbook.getActiveSheet()
    const sheet = workbook.insertSheet(load.sheetName)
    workbook.setActiveSheet(active)
    destination = { kind: 'sheet', sheetId: sheet.getSheetId(), row: 0, column: 0, table: false }
  } else if (load.kind === 'cell') destination = { kind: 'sheet', sheetId: load.sheetId, row: load.row, column: load.column, table: false }
  else if (load.kind === 'data_table') destination = { kind: 'duckdb', table: load.table }
  else destination = { kind: 'none' }
  const error = queries.save({ ...current, destination })
  if (error) throw new ToolError(error)
  const ok = await queries.refresh(current.id, { interactive: false, sources: false })
  if (!ok) throw new ToolError(queries.get(current.id)?.lastError ?? 'The query could not be loaded.')
  const loaded = queries.get(current.id)
  return loaded?.rowCount !== undefined && loaded?.rowCount !== null ? `${loaded.rowCount} rows loaded` : undefined
}
