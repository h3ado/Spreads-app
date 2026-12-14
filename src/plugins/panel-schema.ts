/**
 * Plugin panels are drawn by the app, never by the plugin: a plugin posts a description in
 * this small schema (headings, text, inputs, selects, buttons, tables, simple charts) and the
 * app renders it with its own components (src/plugins/ui/PanelView.tsx), as text only. No
 * HTML, CSS, URLs, styles or scripts can be expressed; anything outside the schema is refused.
 *
 * Pure: the check runs on the main thread for every description a plugin sends.
 */

export type PanelScalar = string | number | boolean | null

export type PanelNode =
  | { type: 'heading'; text: string; level: 1 | 2 | 3 }
  | { type: 'text'; text: string; tone: 'normal' | 'muted' | 'error' | 'success' }
  | { type: 'number'; id: string; label: string; value: number | null; min?: number; max?: number; step?: number }
  | { type: 'input'; id: string; label: string; value: string; placeholder?: string; multiline: boolean }
  | { type: 'select'; id: string; label: string; value: string; options: Array<{ value: string; label: string }> }
  | { type: 'button'; id: string; label: string; variant: 'primary' | 'default' }
  | { type: 'table'; caption?: string; columns: string[]; rows: PanelScalar[][] }
  | { type: 'chart'; chartType: PanelChartType; title?: string; data: Array<Array<string | number | null>> }
  | { type: 'divider' }
  | { type: 'row'; children: PanelNode[] }

export type PanelChartType = 'column' | 'bar' | 'line' | 'area' | 'pie'
export const PANEL_CHART_TYPES: readonly PanelChartType[] = ['column', 'bar', 'line', 'area', 'pie']

export interface PanelUi {
  body: PanelNode[]
}

/** An event the app sends the plugin when the user acts in its panel. */
export interface PanelEvent {
  type: 'click' | 'change'
  /** The element's id. */
  id: string
  value?: string | number | null
  /** Current value of every input, select and number field, by id. */
  values: Record<string, string | number | null>
}

export const PANEL_LIMITS = {
  nodes: 400,
  depth: 3,
  text: 2000,
  label: 80,
  options: 200,
  tableRows: 500,
  tableColumns: 20,
  chartRows: 200,
  chartColumns: 10,
  /** JSON size of one description. */
  bytes: 512 * 1024,
} as const

const ID_RE = /^[A-Za-z][A-Za-z0-9_-]{0,63}$/
// eslint-disable-next-line no-control-regex
const CONTROL_RE = /[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F\u202A-\u202E\u2066-\u2069]/

export type PanelResult = { ok: true; ui: PanelUi } | { ok: false; error: string }

class PanelError extends Error {}

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value)
}

function str(value: unknown, what: string, max: number, optional = false): string {
  if (value === undefined && optional) return ''
  if (typeof value !== 'string') throw new PanelError(`${what} must be text.`)
  if (value.length > max) throw new PanelError(`${what} is longer than ${max} characters.`)
  if (CONTROL_RE.test(value)) throw new PanelError(`${what} contains control characters.`)
  return value
}

function id(value: unknown, what: string, ids: Set<string>): string {
  if (typeof value !== 'string' || !ID_RE.test(value)) throw new PanelError(`${what} needs an id of letters, digits, _ or - (starting with a letter).`)
  if (ids.has(value)) throw new PanelError(`The id "${value}" is used twice.`)
  ids.add(value)
  return value
}

function num(value: unknown, what: string): number | undefined {
  if (value === undefined || value === null) return undefined
  if (typeof value !== 'number' || !Number.isFinite(value)) throw new PanelError(`${what} must be a finite number.`)
  return value
}

function scalar(value: unknown, what: string): PanelScalar {
  if (value === null || value === undefined) return null
  if (typeof value === 'number') {
    if (!Number.isFinite(value)) throw new PanelError(`${what} must be a finite number.`)
    return value
  }
  if (typeof value === 'boolean') return value
  return str(value, what, PANEL_LIMITS.text)
}

/** Checks a panel description; the result is a fresh copy with only the known fields. */
export function validatePanelUi(input: unknown): PanelResult {
  try {
    let size: number
    try {
      size = JSON.stringify(input)?.length ?? 0
    } catch {
      throw new PanelError('The panel description is not plain data.')
    }
    if (size > PANEL_LIMITS.bytes) throw new PanelError(`The panel description is larger than ${PANEL_LIMITS.bytes / 1024} KB.`)
    const body = Array.isArray(input) ? input : isRecord(input) ? input.body : undefined
    if (!Array.isArray(body)) throw new PanelError('A panel description is { body: [ …elements ] }.')
    const state = { count: 0, ids: new Set<string>() }
    return { ok: true, ui: { body: nodes(body, 1, state) } }
  } catch (error) {
    return { ok: false, error: error instanceof PanelError ? error.message : 'The panel description could not be read.' }
  }
}

function nodes(list: unknown[], depth: number, state: { count: number; ids: Set<string> }): PanelNode[] {
  if (depth > PANEL_LIMITS.depth) throw new PanelError(`Rows can be nested at most ${PANEL_LIMITS.depth - 1} deep.`)
  return list.map((raw, i) => {
    state.count++
    if (state.count > PANEL_LIMITS.nodes) throw new PanelError(`A panel can have at most ${PANEL_LIMITS.nodes} elements.`)
    if (!isRecord(raw)) throw new PanelError(`Element ${i + 1} must be an object.`)
    return node(raw, depth, state)
  })
}

function node(raw: Record<string, unknown>, depth: number, state: { count: number; ids: Set<string> }): PanelNode {
  const L = PANEL_LIMITS
  switch (raw.type) {
    case 'heading': {
      const level = raw.level === 1 || raw.level === 3 ? raw.level : 2
      return { type: 'heading', text: str(raw.text, 'A heading', L.label), level }
    }
    case 'text': {
      const tone = raw.tone === 'muted' || raw.tone === 'error' || raw.tone === 'success' ? raw.tone : 'normal'
      return { type: 'text', text: str(raw.text, 'Text', L.text), tone }
    }
    case 'number': {
      const value = raw.value === undefined || raw.value === null ? null : num(raw.value, 'A number field\'s value') ?? null
      const out: PanelNode = { type: 'number', id: id(raw.id, 'A number field', state.ids), label: str(raw.label, 'A number field\'s label', L.label), value }
      const min = num(raw.min, 'min')
      const max = num(raw.max, 'max')
      const step = num(raw.step, 'step')
      if (min !== undefined) out.min = min
      if (max !== undefined) out.max = max
      if (step !== undefined && step > 0) out.step = step
      return out
    }
    case 'input': {
      const out: PanelNode = { type: 'input', id: id(raw.id, 'A text field', state.ids), label: str(raw.label, 'A text field\'s label', L.label), value: str(raw.value, 'A text field\'s value', L.text, true), multiline: raw.multiline === true }
      const placeholder = str(raw.placeholder, 'A placeholder', L.label, true)
      if (placeholder) out.placeholder = placeholder
      return out
    }
    case 'select': {
      if (!Array.isArray(raw.options) || !raw.options.length) throw new PanelError('A select needs a list of options.')
      if (raw.options.length > L.options) throw new PanelError(`A select can have at most ${L.options} options.`)
      const options = raw.options.map((o) => {
        if (typeof o === 'string') return { value: str(o, 'An option', L.label), label: str(o, 'An option', L.label) }
        if (!isRecord(o)) throw new PanelError('An option is text or { value, label }.')
        const value = str(o.value, 'An option\'s value', L.label)
        return { value, label: o.label === undefined ? value : str(o.label, 'An option\'s label', L.label) }
      })
      const selected = raw.value === undefined ? options[0].value : str(raw.value, 'A select\'s value', L.label)
      return { type: 'select', id: id(raw.id, 'A select', state.ids), label: str(raw.label, 'A select\'s label', L.label), value: options.some((o) => o.value === selected) ? selected : options[0].value, options }
    }
    case 'button':
      return { type: 'button', id: id(raw.id, 'A button', state.ids), label: str(raw.label, 'A button\'s label', L.label), variant: raw.variant === 'primary' ? 'primary' : 'default' }
    case 'table': {
      if (!Array.isArray(raw.columns) || raw.columns.length > L.tableColumns) throw new PanelError(`A table needs a list of up to ${L.tableColumns} column names.`)
      const columns = raw.columns.map((c) => str(c, 'A column name', L.label))
      const rowsIn = raw.rows === undefined ? [] : raw.rows
      if (!Array.isArray(rowsIn) || rowsIn.length > L.tableRows) throw new PanelError(`A table can have at most ${L.tableRows} rows.`)
      const rows = rowsIn.map((row) => {
        if (!Array.isArray(row) || row.length > L.tableColumns) throw new PanelError('Each table row must be a list of values.')
        return row.map((v) => scalar(v, 'A table value'))
      })
      const out: PanelNode = { type: 'table', columns, rows }
      const caption = str(raw.caption, 'A table caption', L.label, true)
      if (caption) out.caption = caption
      return out
    }
    case 'chart': {
      if (typeof raw.chartType !== 'string' || !PANEL_CHART_TYPES.includes(raw.chartType as PanelChartType)) throw new PanelError(`A chart's chartType must be one of ${PANEL_CHART_TYPES.join(', ')}.`)
      if (!Array.isArray(raw.data) || raw.data.length < 2 || raw.data.length > L.chartRows + 1) throw new PanelError(`A chart needs a header row and 1 to ${L.chartRows} data rows.`)
      const data = raw.data.map((row) => {
        if (!Array.isArray(row) || !row.length || row.length > L.chartColumns) throw new PanelError(`Each chart row must be a list of up to ${L.chartColumns} values.`)
        return row.map((v) => {
          const value = scalar(v, 'A chart value')
          return typeof value === 'boolean' ? String(value) : value
        })
      })
      const out: PanelNode = { type: 'chart', chartType: raw.chartType as PanelChartType, data }
      const title = str(raw.title, 'A chart title', L.label, true)
      if (title) out.title = title
      return out
    }
    case 'divider':
      return { type: 'divider' }
    case 'row': {
      if (!Array.isArray(raw.children)) throw new PanelError('A row needs a list of children.')
      return { type: 'row', children: nodes(raw.children, depth + 1, state) }
    }
    default:
      throw new PanelError(`Unknown panel element ${JSON.stringify(String(raw.type)).slice(0, 40)}.`)
  }
}

/** The current values of a panel's fields, as the plugin first described them. */
export function initialValues(ui: PanelUi): Record<string, string | number | null> {
  const out: Record<string, string | number | null> = {}
  const walk = (list: PanelNode[]) => {
    for (const n of list) {
      if (n.type === 'input' || n.type === 'select') out[n.id] = n.value
      else if (n.type === 'number') out[n.id] = n.value
      else if (n.type === 'row') walk(n.children)
    }
  }
  walk(ui.body)
  return out
}
