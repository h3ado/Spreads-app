/**
 * The tools Claude may call, as sent to the API. Read tools run as soon as Claude
 * asks; write tools only describe a change, which the user approves first.
 *
 * Kept byte-stable on purpose: tools render first in the prompt, so any change to
 * this list (order, wording, key order) invalidates the whole prompt cache. The list
 * is sorted by name and built once. Schemas avoid the keywords strict tool use does
 * not support (numeric and length limits); those limits are checked in the executors.
 */
import type Anthropic from '@anthropic-ai/sdk'
import { CHART_TYPES } from '../../charts/catalog'
import { BUILD_ROLES } from './validate'

export interface Schema {
  type?: string | string[]
  description?: string
  properties?: Record<string, Schema>
  required?: string[]
  additionalProperties?: false
  items?: Schema
  enum?: readonly (string | number | boolean | null)[]
}

export const READ_TOOLS = [
  'describe_selection', 'evaluate_formula', 'find', 'list_names', 'list_sheets', 'list_test_results', 'query_data_table', 'read_range',
  'summarize_model', 'trace_dependents', 'trace_precedents',
  // Model review (src/ai/review), added with "Explain this number".
  'explain_cell',
] as const
export const WRITE_TOOLS = [
  'add_conditional_format', 'add_sheet', 'apply_cell_style', 'build_sheet', 'create_chart', 'create_pivot', 'define_name', 'delete_columns',
  'delete_rows', 'fix_formula', 'format_range', 'freeze_panes', 'insert_columns', 'insert_rows', 'rename_sheet', 'set_column_widths',
  'sort_range', 'write_range',
  // Queries (src/query), added with task mode.
  'add_query_steps', 'create_query', 'load_query',
] as const
/**
 * Tools answered by the caller rather than the workbook: task mode's plan and fix-step
 * proposals (src/ai/agent). Only sent in task mode, never in a free conversation.
 */
export const CONTROL_TOOLS = [
  'propose_fix_step', 'propose_plan',
  // "Audit this model" (src/ai/agent/audit.ts): read-only checks answered by the app, and the final report.
  'audit_error_checks', 'audit_inputs', 'audit_lint', 'audit_model_check', 'audit_tests', 'report_audit',
] as const

export type ReadToolName = typeof READ_TOOLS[number]
export type WriteToolName = typeof WRITE_TOOLS[number]
export type ControlToolName = typeof CONTROL_TOOLS[number]
export type ToolName = ReadToolName | WriteToolName | ControlToolName

export function isReadTool(name: string): name is ReadToolName {
  return (READ_TOOLS as readonly string[]).includes(name)
}

export function isWriteTool(name: string): name is WriteToolName {
  return (WRITE_TOOLS as readonly string[]).includes(name)
}

export function isControlTool(name: string): name is ControlToolName {
  return (CONTROL_TOOLS as readonly string[]).includes(name)
}

const str = (description: string): Schema => ({ type: 'string', description })
const int = (description: string): Schema => ({ type: 'integer', description })
const bool = (description: string): Schema => ({ type: 'boolean', description })
const obj = (properties: Record<string, Schema>, required: string[] = []): Schema => ({
  type: 'object', properties, required, additionalProperties: false,
})

const RANGE = 'A1 reference, optionally with a sheet name: "B2", "A1:C10", "Model!A1:F40", "\'My sheet\'!B:B". Without a sheet name the sheet in view is used.'
const SHEET = 'Sheet name. Omit for the sheet in view.'
const COLOR = 'CSS hex colour such as "#1f6feb".'
const QUERY_STEPS = 'Step types and fields (column names as in the source): {"type":"transform","columns":[...],"op":"trim"|"clean"|"upper"|"lower"|"proper"}; {"type":"changeType","changes":[{"column":...,"to":"text"|"number"|"integer"|"boolean"|"date"|"datetime"}]}; {"type":"removeDuplicates","columns":[] (empty = all)}; {"type":"filter","group":{"join":"and"|"or","items":[{"column":...,"op":"equals"|"notEquals"|"contains"|"gt"|"gte"|"lt"|"lte"|"between"|"blank"|"notBlank","value":...,"value2":...}]}}; {"type":"replace","columns":[...],"find":...,"replace":...,"match":"exact"|"contains"}; {"type":"fill","columns":[...],"direction":"down"|"up"}; {"type":"rename","renames":[{"from":...,"to":...}]}; {"type":"keepColumns"|"removeColumns","columns":[...]}; {"type":"addColumn","name":...,"expression":"[Price] * [Units]"}; {"type":"sort","keys":[{"column":...,"descending":true}]}; {"type":"groupBy","keys":[...],"aggregates":[{"name":...,"op":"sum"|"avg"|"min"|"max"|"count"|"countRows"|"countDistinct","column":...}]}; {"type":"split","column":...,"mode":"delimiter","delimiter":",","at":"each","parts":2}; {"type":"unpivot","columns":[...],"mode":"selected","attribute":"Attribute","value":"Value"}; {"type":"keepRows","mode":"top"|"bottom","count":10}; text steps on one column in place (result is text; blanks stay blank): {"type":"extract","column":...,"mode":"first"|"last"|"range"|"before"|"after"|"between"|"token"|"digits"|"initials","count":3,"start":1,"delimiter":"-","endDelimiter":")","index":2 (token: 1-based, -1 = last),"fromEnd":true (before/after the last occurrence)}; {"type":"affix","column":...,"prefix":"ID-","suffix":"","padLength":5,"padChar":"0"}; {"type":"formatNumber","column":...,"decimals":2,"thousands":true}; {"type":"formatDate","column":...,"from":"dd/mm/yyyy" (text columns),"to":"yyyy-mm-dd"} (patterns d dd m mm mmm mmmm yy yyyy ddd dddd); {"type":"mapValues","column":...,"pairs":[{"from":"Y","to":"Yes"}],"otherwise":"keep"|"blank"}; {"type":"mask","column":...,"pattern":"(###) ###-####"}; transform op may also be "collapse" (trim and collapse inner spaces); mergeColumns takes "keep":true to keep the merged columns; bank steps: {"type":"amount","mode":"single","column":...,"decimal":"."|",","flip":false,"name":"Amount"} or {"type":"amount","mode":"inOut","moneyIn":...,"moneyOut":...,"decimal":".","name":"Amount"} (text like "(1,234.56)" or "12.00 DR" to a signed number, replacing the columns read); {"type":"categorise","column":"Description","amountColumn":"Amount","name":"Category","rulesTable":"Category_Rules"} or with "rules":[{"match":"contains"|"startsWith"|"equals"|"regex","pattern":"TESCO","category":"Groceries","min":-100,"max":0,"priority":10}].'

interface Definition {
  name: ToolName
  description: string
  schema: Schema
  /** False where the schema needs union types or many optional fields (see TOOLS). */
  strict: boolean
}

const DEFINITIONS: Definition[] = [
  // ------------------------------------------------------------------ read
  {
    name: 'list_sheets',
    description: 'Lists the workbook\'s sheets in order with each one\'s used range, and the charts, pivot tables and tables on it, plus the workbook\'s data tables (queried with query_data_table) and its data model (relationships between data tables, measures, calculated columns) when it has one. Call this first when you do not yet know the workbook\'s layout.',
    schema: obj({}),
    strict: true,
  },
  {
    name: 'read_range',
    description: 'Reads cells: each non-empty cell\'s value, and optionally its formula and number format. Returns at most 2,000 cells per call; when truncated the result says which range to request next. Read before writing, and read again after a change to check results.',
    schema: obj({
      range: str(RANGE),
      include_formulas: bool('Include formula text for formula cells. Default true.'),
      include_formats: bool('Include number formats. Default false.'),
    }, ['range']),
    strict: true,
  },
  {
    name: 'find',
    description: 'Finds cells whose value (or formula text) contains or equals the query, across the workbook or within a sheet or range. Returns up to 200 matches with addresses.',
    schema: obj({
      query: str('Text or number to look for (case-insensitive).'),
      sheet: str('Limit the search to this sheet.'),
      range: str(`Limit the search to this range. ${RANGE}`),
      match: { type: 'string', enum: ['contains', 'exact'], description: 'Default contains.' },
      look_in: { type: 'string', enum: ['values', 'formulas'], description: 'Search shown values or formula text. Default values.' },
    }, ['query']),
    strict: true,
  },
  {
    name: 'describe_selection',
    description: 'Describes what the user has selected: the sheet, the selected range and active cell, and the cells in and around it (values and formulas). Use when the user says "this", "here" or "the selection".',
    schema: obj({}),
    strict: true,
  },
  {
    name: 'list_names',
    description: 'Lists the workbook\'s defined names with what they refer to, their scope and comment.',
    schema: obj({}),
    strict: true,
  },
  {
    name: 'list_test_results',
    description: 'Lists the workbook\'s spreadsheet tests (Review > Spreadsheet Tests: rules such as "totals tie" or "no errors in range" checked on every recalculation) with their latest pass/fail status and failing cells.',
    schema: obj({}),
    strict: false,
  },
  {
    name: 'trace_precedents',
    description: 'Lists the cells and ranges a formula cell reads (its precedents). Direct ones by default, or every level.',
    schema: obj({ cell: str(`One cell. ${RANGE}`), all_levels: bool('Follow precedents of precedents. Default false.') }, ['cell']),
    strict: true,
  },
  {
    name: 'trace_dependents',
    description: 'Lists the formula cells that read a cell (its dependents). Direct ones by default, or every level.',
    schema: obj({ cell: str(`One cell. ${RANGE}`), all_levels: bool('Follow dependents of dependents. Default false.') }, ['cell']),
    strict: true,
  },
  {
    name: 'evaluate_formula',
    description: 'Steps through the calculation of the formula in one cell, as Excel\'s Evaluate Formula does: each step shows the formula with one more part replaced by its value. Use it to explain a formula or find where an error comes from.',
    schema: obj({ cell: str(`One cell holding a formula. ${RANGE}`) }, ['cell']),
    strict: true,
  },
  {
    name: 'query_data_table',
    description: 'Runs one read-only SQL SELECT (DuckDB dialect) against the workbook\'s data tables (listed by list_sheets) and returns up to 200 rows. Use for large imported data that is not in the grid.',
    schema: obj({ sql: str('A single SELECT or WITH ... SELECT statement. Refer to data tables by name.') }, ['sql']),
    strict: true,
  },
  {
    name: 'summarize_model',
    description: 'Summarises how the workbook calculates, from the formula reference graph, so you need not read every cell: per sheet the formula/input/output counts; input cells (constants that formulas read, grouped into blocks with their row labels); output cells (formulas nothing else reads); references flowing between sheets; defined names; spreadsheet test results; cells showing errors; circular references. Lists are capped; counts are complete. Start here to explain or review a model, then read_range only what you need.',
    schema: obj({ sheet: str('Limit inputs, outputs and errors to this sheet. Omit for the whole workbook.') }),
    strict: false,
  },
  {
    name: 'explain_cell',
    description: 'Returns how one cell\'s value is worked out: its precedent chain from the formula graph, level by level across sheets (up to 4 levels and 60 cells), with each cell\'s formula, value, displayed text, row label, column heading, defined names and table column. Big ranges are summarised. Use it to explain a number; cite cells as it writes them.',
    schema: obj({ cell: str(`One cell. ${RANGE}`) }, ['cell']),
    strict: false,
  },
  // ------------------------------------------------------------------ write (proposals)
  {
    name: 'build_sheet',
    description: 'Proposes building (or adding to) a whole sheet in ONE change: sections of values and formulas, each styled by its role, plus number formats, column widths, frozen panes, defined names and a chart. The sheet is created at the end of the workbook if it does not exist. Roles: "input" (typed assumptions, blue on cream: the finance input colour), "calculation" and "output" (formulas only: a typed number there is refused; outputs are bold), "header", "title", "label", "note". Text starting with "=" is a formula. Formulas may refer to other sheets (coloured green as links), including sheets built by other build_sheet calls in the same turn. Only functions this app supports are accepted. Needs the user\'s approval; the whole proposal applies as one undo step.',
    schema: obj({
      sheet: str('Sheet name; created if missing.'),
      sections: {
        type: 'array',
        description: 'Blocks of cells in reading order. Sections must not overlap.',
        items: obj({
          range: str('Range on this sheet without a sheet name, e.g. "B4:B9", or just its top-left cell.'),
          role: { type: 'string', enum: BUILD_ROLES },
          values: { type: 'array', description: 'Rows of cell values matching the range.', items: { type: 'array', items: { type: ['string', 'number', 'boolean', 'null'] } } },
          number_format: str('Excel number format for the whole section, e.g. "#,##0_);(#,##0)", "0.0%", "$#,##0".'),
          bold: bool('Bold on or off (overrides the role).'),
        }, ['range', 'role', 'values']),
      },
      column_widths: {
        type: 'array',
        description: 'Column widths in pixels.',
        items: obj({ column: str('Column letter or span, e.g. "A" or "C:N".'), width: int('Pixels, 20-800.') }, ['column', 'width']),
      },
      freeze: obj({ rows: int('Rows to freeze at the top.'), columns: int('Columns to freeze at the left.') }, ['rows', 'columns']),
      names: {
        type: 'array',
        description: 'Workbook-level defined names for key inputs or outputs on this sheet.',
        items: obj({ name: str('Name such as "GrowthRate".'), cell: str('Cell or range on this sheet, e.g. "C4".'), comment: str('Optional description.') }, ['name', 'cell']),
      },
      chart: obj({
        chart_type: { type: 'string', enum: CHART_TYPES },
        range: str('Range on this sheet to chart (labels in the first row or column), e.g. "B12:G13".'),
        title: str('Chart title.'),
      }, ['chart_type', 'range']),
    }, ['sheet', 'sections']),
    strict: false,
  },
  {
    name: 'set_column_widths',
    description: 'Proposes column widths in pixels. Needs the user\'s approval.',
    schema: obj({
      sheet: str(SHEET),
      columns: { type: 'array', description: 'Columns and their widths.', items: obj({ column: str('Column letter or span, e.g. "A" or "C:N".'), width: int('Pixels, 20-800.') }, ['column', 'width']) },
    }, ['columns']),
    strict: false,
  },
  {
    name: 'freeze_panes',
    description: 'Proposes freezing the top rows and left columns of a sheet (0 and 0 unfreezes). Needs the user\'s approval.',
    schema: obj({ sheet: str(SHEET), rows: int('Rows to freeze at the top (0-100).'), columns: int('Columns to freeze at the left (0-30).') }, ['rows', 'columns']),
    strict: false,
  },
  {
    name: 'apply_cell_style',
    description: 'Proposes applying a named cell style (Home > Cell Styles) to a range, e.g. "Input", "Calculation", "Output", "Check Cell", "Note", "Total", "Heading 1"-"Heading 4", "Title", "Good", "Bad", "Neutral", "Percent", "Comma", "Currency", "Accent1"-"Accent6". Needs the user\'s approval.',
    schema: obj({ range: str(RANGE), style: str('Cell style name.') }, ['range', 'style']),
    strict: false,
  },
  {
    name: 'fix_formula',
    description: 'Proposes replacing the formula in one cell to fix an error, optionally emptying cells that block a spill. Before the user decides, the app evaluates the new formula and shows the before and after values of the cell, its spill area and the cells that depend on it. Needs the user\'s approval.',
    schema: obj({
      cell: str(`The cell to fix. ${RANGE}`),
      formula: str('The complete new formula, starting with "=".'),
      clear: str('Optional range on the same sheet to empty (cells blocking a spill).'),
      explanation: str('One or two sentences: the cause and how the new formula fixes it.'),
    }, ['cell', 'formula', 'explanation']),
    strict: false,
  },
  {
    name: 'write_range',
    description: 'Proposes writing values and/or formulas into a range. The user reviews and approves every write before anything changes; the result tells you what was applied and the recalculated values. `values` is a grid of rows matching the range\'s shape (or starting at its top-left cell). Text starting with "=" is a formula; null or "" clears a cell.',
    schema: obj({
      range: str(RANGE),
      values: {
        type: 'array',
        description: 'Rows of cell values.',
        items: { type: 'array', items: { type: ['string', 'number', 'boolean', 'null'] } },
      },
    }, ['range', 'values']),
    strict: false,
  },
  {
    name: 'format_range',
    description: 'Proposes formatting a range: number format, bold, italic, font and fill colour, horizontal alignment, borders. Only the given properties change. Needs the user\'s approval.',
    schema: obj({
      range: str(RANGE),
      number_format: str('Excel number format code such as "#,##0.00", "0%", "yyyy-mm-dd", "$#,##0".'),
      bold: bool('Bold on or off.'),
      italic: bool('Italic on or off.'),
      font_color: str(COLOR),
      fill_color: str(`Background colour. ${COLOR}`),
      horizontal_alignment: { type: 'string', enum: ['left', 'center', 'right'] },
      borders: { type: 'string', enum: ['all', 'outside', 'bottom', 'none'], description: 'Thin borders to draw.' },
    }, ['range']),
    strict: false,
  },
  {
    name: 'insert_rows',
    description: 'Proposes inserting empty rows above a row. Needs the user\'s approval.',
    schema: obj({ sheet: str(SHEET), before_row: int('1-based row number; the new rows go above it.'), count: int('How many rows (1-1000).') }, ['before_row', 'count']),
    strict: true,
  },
  {
    name: 'insert_columns',
    description: 'Proposes inserting empty columns to the left of a column. Needs the user\'s approval.',
    schema: obj({ sheet: str(SHEET), before_column: str('Column letter, e.g. "C"; the new columns go to its left.'), count: int('How many columns (1-100).') }, ['before_column', 'count']),
    strict: true,
  },
  {
    name: 'delete_rows',
    description: 'Proposes deleting rows. Needs the user\'s approval.',
    schema: obj({ sheet: str(SHEET), start_row: int('1-based first row to delete.'), count: int('How many rows.') }, ['start_row', 'count']),
    strict: true,
  },
  {
    name: 'delete_columns',
    description: 'Proposes deleting columns. Needs the user\'s approval.',
    schema: obj({ sheet: str(SHEET), start_column: str('First column letter to delete.'), count: int('How many columns.') }, ['start_column', 'count']),
    strict: true,
  },
  {
    name: 'add_sheet',
    description: 'Proposes adding a new empty sheet at the end. Needs the user\'s approval.',
    schema: obj({ name: str('Name of the new sheet.') }, ['name']),
    strict: true,
  },
  {
    name: 'rename_sheet',
    description: 'Proposes renaming a sheet. Needs the user\'s approval.',
    schema: obj({ sheet: str('Current sheet name.'), new_name: str('New sheet name.') }, ['sheet', 'new_name']),
    strict: true,
  },
  {
    name: 'create_chart',
    description: 'Proposes a chart of a range (first row or column as labels, like Excel). Needs the user\'s approval.',
    schema: obj({
      chart_type: { type: 'string', enum: CHART_TYPES },
      source_range: str(RANGE),
      title: str('Chart title. Omit for none.'),
    }, ['chart_type', 'source_range']),
    strict: true,
  },
  {
    name: 'create_pivot',
    description: 'Proposes a pivot table summarising a range whose first row holds column headers. Fields are named by those headers. Needs the user\'s approval.',
    schema: obj({
      source_range: str(RANGE),
      rows: { type: 'array', items: { type: 'string' }, description: 'Header names to group by in rows.' },
      columns: { type: 'array', items: { type: 'string' }, description: 'Header names to spread across columns.' },
      values: {
        type: 'array',
        description: 'Fields to summarise.',
        items: obj({
          column: str('Header name.'),
          aggregate: { type: 'string', enum: ['sum', 'count', 'average', 'min', 'max', 'countDistinct', 'median'] },
        }, ['column', 'aggregate']),
      },
      destination: str('Top-left cell for the pivot, e.g. "Summary!A1". Omit to put it on a new sheet.'),
    }, ['source_range', 'rows', 'columns', 'values']),
    strict: true,
  },
  {
    name: 'define_name',
    description: 'Proposes a workbook-level defined name (or changes one with the same name). Needs the user\'s approval.',
    schema: obj({
      name: str('Name such as "TaxRate".'),
      refers_to: str('What it refers to, starting with "=": a range ("=Model!$B$2") or a formula.'),
      comment: str('Optional description.'),
    }, ['name', 'refers_to']),
    strict: true,
  },
  {
    name: 'add_conditional_format',
    description: 'Proposes a conditional formatting rule on a range. Comparison rules use `value` (and `value2` for between) and colour the cell with fill_color/font_color; color_scale and data_bar need no values. Needs the user\'s approval.',
    schema: obj({
      range: str(RANGE),
      rule: { type: 'string', enum: ['greater_than', 'less_than', 'between', 'equal_to', 'text_contains', 'duplicate_values', 'top_n', 'color_scale', 'data_bar'] },
      value: str('Comparison value (a number or text), or N for top_n.'),
      value2: str('Upper bound for between.'),
      fill_color: str(COLOR),
      font_color: str(COLOR),
    }, ['range', 'rule']),
    strict: false,
  },
  {
    name: 'sort_range',
    description: 'Proposes sorting the rows of a range by one or more columns. Needs the user\'s approval.',
    schema: obj({
      range: str(RANGE),
      has_header: bool('Whether the first row is a header that stays on top.'),
      keys: {
        type: 'array',
        description: 'Sort keys, most important first.',
        items: obj({ column: str('Column letter inside the range.'), ascending: bool('Ascending (A-Z, smallest first).') }, ['column', 'ascending']),
      },
    }, ['range', 'has_header', 'keys']),
    strict: true,
  },
  // ------------------------------------------------------------------ queries (write: proposals)
  {
    name: 'create_query',
    description: `Proposes a new query (Data > Get & Transform): it reads a source, applies cleaning steps and is saved in the workbook; load it into cells with load_query (in the same turn is fine). Give exactly one source. ${QUERY_STEPS} Before the user decides, the app runs the query and shows its columns and row count; a step that cannot run is refused with the reason. Needs the user's approval.`,
    schema: obj({
      name: str('Query name, unique in the workbook, e.g. "Clean sales".'),
      source_range: str(`Cells whose first row holds the column names. ${RANGE}`),
      source_query: str('Name of another query whose result this one starts from.'),
      source_table: str('Name of a data table (listed by list_sheets).'),
      steps: { type: 'array', description: 'Steps in order.', items: { type: 'object', description: 'One step: {"type": ..., ...its fields}.' } },
    }, ['name']),
    strict: false,
  },
  {
    name: 'add_query_steps',
    description: `Proposes adding steps to the end of an existing query (or one created earlier in this turn). ${QUERY_STEPS} If the query is loaded, load_query it again to refresh the cells. Needs the user's approval.`,
    schema: obj({
      query: str('Query name.'),
      steps: { type: 'array', description: 'Steps to add, in order.', items: { type: 'object', description: 'One step: {"type": ..., ...its fields}.' } },
    }, ['query', 'steps']),
    strict: false,
  },
  {
    name: 'load_query',
    description: 'Proposes loading (or reloading) a query\'s result: into a new sheet, at a cell, into a data table, or nowhere ("connection_only", for other queries to use). The load is one undo step with the rest of the proposal. Needs the user\'s approval.',
    schema: obj({
      query: str('Query name.'),
      destination: { type: 'string', enum: ['new_sheet', 'cell', 'data_table', 'connection_only'] },
      sheet_name: str('new_sheet: the new sheet\'s name (default: the query name).'),
      cell: str('cell: top-left cell of the result, e.g. "Report!A1".'),
      table_name: str('data_table: table name (letters, digits and _).'),
    }, ['query', 'destination']),
    strict: false,
  },
  // ------------------------------------------------------------------ task mode (answered by the app)
  {
    name: 'propose_plan',
    description: 'Task mode only. Proposes the numbered plan for the user\'s task: each step has a short title, the write tools it will use (read tools are always available), and the result to expect. Nothing runs until the user approves the plan; they may edit or remove steps. After calling this, stop.',
    schema: obj({
      summary: str('One sentence: what the plan does.'),
      steps: {
        type: 'array',
        description: 'Steps in order, each one reviewable change.',
        items: obj({
          title: str('Imperative title, e.g. "Pivot revenue by region and month".'),
          tools: { type: 'array', items: { type: 'string' }, description: 'Write tools this step uses (may be empty for a step that only reads).' },
          expected_result: str('What will exist when the step is done, e.g. "Sheet \'Clean data\' with 120 rows, no blanks in Region".'),
          details: str('Optional specifics for doing the step (ranges, columns, formulas).'),
        }, ['title', 'tools', 'expected_result']),
      },
    }, ['summary', 'steps']),
    strict: false,
  },
  {
    name: 'propose_fix_step',
    description: 'Task mode only. After a step\'s self-check found errors or failing checks: proposes ONE fix step, which is added to the plan right after the step and counts against the task budget. After calling this, stop.',
    schema: obj({
      explanation: str('One or two sentences: what went wrong and why.'),
      title: str('Imperative title of the fix, e.g. "Guard the division against zero units".'),
      tools: { type: 'array', items: { type: 'string' }, description: 'Write tools the fix uses.' },
      expected_result: str('What the self-check should show afterwards.'),
      details: str('Optional specifics: cells and the corrected formulas.'),
    }, ['explanation', 'title', 'tools', 'expected_result']),
    strict: false,
  },
  // ------------------------------------------------------------------ model audit (answered by the app)
  {
    name: 'audit_model_check',
    description: 'Model audit only. Runs the finance model check over every sheet: circular references, formulas inconsistent with their row or column, totals that omit adjacent cells, hard-coded numbers inside formulas, numbers stored as text, references to empty cells; plus the model integrity checks: typed numbers in forecast columns, thousands/millions mixed, cost sign conventions and double negatives, totals and balance-sheet/cash checks that do not tie, circularity without a breaker, period mix-ups in totals (with suggested fixes). Returns counts by rule and severity (integrity counts under `integrity`) and a capped list of cells.',
    schema: obj({}),
    strict: false,
  },
  {
    name: 'audit_error_checks',
    description: 'Model audit only. Runs Excel\'s error-checking rules that the model check does not cover: formulas showing an error value, two-digit years in text, inconsistent calculated columns in tables. Returns counts and a capped list of cells.',
    schema: obj({}),
    strict: false,
  },
  {
    name: 'audit_lint',
    description: 'Model audit only. Runs the formula linter over every formula cell (batched and capped), comparing each with its neighbours: ranges shorter than the pattern, mixed anchoring, hard-coded numbers, totals that include themselves, approximate lookups, unknown functions, #REF! references. Returns counts by rule and a capped list.',
    schema: obj({}),
    strict: false,
  },
  {
    name: 'audit_tests',
    description: 'Model audit only. Runs the workbook\'s spreadsheet tests (Review > Spreadsheet Tests) and returns the failing ones with their cells.',
    schema: obj({}),
    strict: false,
  },
  {
    name: 'audit_inputs',
    description: 'Model audit only. Looks at the model\'s inputs: typed numbers in the middle of a row or column of formulas (hard-coded inputs that break a pattern), and labelled input numbers that no formula reads (unused inputs).',
    schema: obj({}),
    strict: false,
  },
  {
    name: 'report_audit',
    description: 'Model audit only. Ends the audit with the final report shown to the user: every grouped finding with its severity. Call it once, last.',
    schema: obj({
      summary: str('Two or three sentences: the overall state of the model and the top issues.'),
      findings: {
        type: 'array',
        description: 'Grouped findings, most important first.',
        items: obj({
          severity: { type: 'string', enum: ['high', 'medium', 'low'], description: 'high: wrong numbers now; medium: fragile; low: tidiness.' },
          title: str('Short title, e.g. "Q3 revenue formula breaks the row pattern".'),
          cells: { type: 'array', items: { type: 'string' }, description: 'Cells or ranges as the audit tools wrote them, e.g. "Model!C7".' },
          explanation: str('One or two sentences in plain English.'),
          fix: str('Optional: the fix applied or proposed.'),
        }, ['severity', 'title', 'cells', 'explanation']),
      },
    }, ['summary', 'findings']),
    strict: false,
  },
]

export function schemaOf(name: string): Schema | null {
  return DEFINITIONS.find((d) => d.name === name)?.schema ?? null
}

/**
 * Strict tool use is limited per request (as documented when this was written: 20 strict
 * tools, 24 optional parameters across them), so the two write tools with many optional
 * fields are not strict; every input is validated in the loop either way.
 *
 * The tool list sent with every request. Built once and frozen, sorted by name.
 * `eager_input_streaming` streams large inputs (a big write_range) as they are
 * generated; the loop validates every parsed input against its schema before use.
 */
const ALL_TOOLS: readonly Anthropic.Beta.BetaTool[] = Object.freeze(
  [...DEFINITIONS]
    .sort((a, b) => a.name.localeCompare(b.name))
    .map((d): Anthropic.Beta.BetaTool => ({
      name: d.name,
      description: d.description,
      input_schema: d.schema as Anthropic.Beta.BetaTool.InputSchema,
      ...(d.strict ? { strict: true } : {}),
      eager_input_streaming: true,
    })),
)

/** The free conversation's tools: everything except task mode's control tools. */
export const TOOLS: readonly Anthropic.Beta.BetaTool[] = Object.freeze(ALL_TOOLS.filter((tool) => !isControlTool(tool.name)))

const subsets = new Map<string, readonly Anthropic.Beta.BetaTool[]>()

/**
 * A fixed subset of the tools (control tools included) for a guided action or a task step: same order and bytes, so each action's
 * tool list caches on its own. Built once per distinct set.
 */
export function toolsFor(names: readonly ToolName[]): readonly Anthropic.Beta.BetaTool[] {
  const key = [...names].sort().join(',')
  let list = subsets.get(key)
  if (!list) {
    list = Object.freeze(ALL_TOOLS.filter((tool) => names.includes(tool.name as ToolName)))
    subsets.set(key, list)
  }
  return list
}
