/**
 * Checks a tool input against its schema before anything runs. With eager input
 * streaming the API no longer validates tool inputs, and the SDK's tolerant JSON
 * parser can hand back a silently truncated object, so this is the only guard
 * between a cut-off or malformed input and the workbook (shared/tool-use-concepts.md,
 * "Eager input streaming"). Covers the subset of JSON Schema the tool schemas use.
 */
import type { Schema } from './schemas'

function typeOf(value: unknown): string {
  if (value === null) return 'null'
  if (Array.isArray(value)) return 'array'
  if (typeof value === 'number') return Number.isInteger(value) ? 'integer' : 'number'
  return typeof value
}

function matchesType(value: unknown, type: string): boolean {
  const actual = typeOf(value)
  return actual === type || (type === 'number' && actual === 'integer')
}

/** @returns the problems found, empty when the input is valid */
export function validateInput(value: unknown, schema: Schema, path = 'input'): string[] {
  const errors: string[] = []
  if (schema.type !== undefined) {
    const types = Array.isArray(schema.type) ? schema.type : [schema.type]
    if (!types.some((type) => matchesType(value, type))) return [`${path} must be ${types.join(' or ')}`]
  }
  if (schema.enum && !schema.enum.includes(value as never)) errors.push(`${path} must be one of ${schema.enum.join(', ')}`)
  if (typeOf(value) === 'object' && schema.properties) {
    const record = value as Record<string, unknown>
    for (const key of schema.required ?? []) if (!(key in record)) errors.push(`${path}.${key} is required`)
    for (const [key, item] of Object.entries(record)) {
      const child = schema.properties[key]
      if (!child) {
        if (schema.additionalProperties === false) errors.push(`${path}.${key} is not allowed`)
        continue
      }
      errors.push(...validateInput(item, child, `${path}.${key}`))
    }
  }
  if (Array.isArray(value) && schema.items) value.forEach((item, i) => errors.push(...validateInput(item, schema.items!, `${path}[${i}]`)))
  return errors
}

// ------------------------------------------------------------------ semantic checks
//
// The schema says what shape an input has; these say whether it makes sense, before
// anything is proposed. They are pure (no workbook), so the model gets every problem
// back in one tool result and can correct the call. Checks that need the workbook
// (the sheet exists, the functions are supported) are made when the change is prepared.

const CELL_REF = /^\$?[A-Za-z]{1,3}\$?[0-9]{1,7}$/
const RANGE_REF = /^\$?[A-Za-z]{1,3}\$?[0-9]{1,7}(?::\$?[A-Za-z]{1,3}\$?[0-9]{1,7})?$/
const NAME = /^[A-Za-z_\\][A-Za-z0-9_.]*$/
const SHEET_NAME = /^[^\\/?*[\]:]{1,31}$/
export const BUILD_ROLES = ['title', 'header', 'label', 'input', 'calculation', 'output', 'note'] as const
export const MAX_BUILD_CELLS = 10_000
const MAX_SECTIONS = 300

export interface Box { startRow: number; endRow: number; startColumn: number; endColumn: number }

function column(letters: string): number {
  let n = 0
  for (const ch of letters.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64)
  return n - 1
}

/** A range inside one sheet (`B3`, `B3:D9`), zero-based; null when it is not one. A sheet prefix is not allowed. */
export function localRange(text: unknown): Box | null {
  if (typeof text !== 'string') return null
  const ref = text.trim()
  if (!RANGE_REF.test(ref)) return null
  const [a, b = a] = ref.replace(/\$/g, '').split(':')
  const parse = (cell: string) => {
    const m = /^([A-Za-z]{1,3})([0-9]{1,7})$/.exec(cell)!
    return { row: Number(m[2]) - 1, column: column(m[1]) }
  }
  const p = parse(a)
  const q = parse(b)
  if (p.row < 0 || q.row < 0) return null
  return { startRow: Math.min(p.row, q.row), endRow: Math.max(p.row, q.row), startColumn: Math.min(p.column, q.column), endColumn: Math.max(p.column, q.column) }
}

function address(row: number, col: number): string {
  let n = col + 1
  let out = ''
  while (n > 0) {
    const rem = (n - 1) % 26
    out = String.fromCharCode(65 + rem) + out
    n = Math.floor((n - 1) / 26)
  }
  return `${out}${row + 1}`
}

function checkName(name: unknown, path: string, errors: string[]): void {
  if (typeof name !== 'string' || !NAME.test(name) || name.length > 255 || /^[A-Za-z]{1,3}[0-9]+$/.test(name) || /^[rRcC]$/.test(name) || /^(TRUE|FALSE)$/i.test(name)) {
    errors.push(`${path} "${String(name)}" is not a valid defined name (start with a letter or _, no spaces, not like a cell address).`)
  }
}

function checkFormat(format: unknown, path: string, errors: string[]): void {
  if (format === undefined) return
  // eslint-disable-next-line no-control-regex
  if (typeof format !== 'string' || !format.trim() || format.length > 100 || /[\u0000-\u001f]/.test(format)) errors.push(`${path} must be an Excel number format code of at most 100 characters.`)
}

function checkWidths(widths: unknown, path: string, errors: string[]): void {
  if (widths === undefined) return
  if (!Array.isArray(widths) || widths.length > 100) {
    errors.push(`${path} must be a list of at most 100 entries.`)
    return
  }
  widths.forEach((entry: { column?: unknown; width?: unknown }, i) => {
    const columns = typeof entry?.column === 'string' ? entry.column.trim() : ''
    if (!/^[A-Za-z]{1,3}(?::[A-Za-z]{1,3})?$/.test(columns)) errors.push(`${path}[${i}].column must be a column letter or span such as "B" or "B:M".`)
    if (typeof entry?.width !== 'number' || !Number.isInteger(entry.width) || entry.width < 20 || entry.width > 800) errors.push(`${path}[${i}].width must be a whole number of pixels from 20 to 800.`)
  })
}

function checkFreeze(freeze: unknown, path: string, errors: string[]): void {
  if (freeze === undefined) return
  const f = freeze as { rows?: unknown; columns?: unknown }
  const ok = (v: unknown, max: number) => typeof v === 'number' && Number.isInteger(v) && v >= 0 && v <= max
  if (!ok(f?.rows, 100)) errors.push(`${path}.rows must be a whole number from 0 to 100.`)
  if (!ok(f?.columns, 30)) errors.push(`${path}.columns must be a whole number from 0 to 30.`)
}

/**
 * build_sheet: every section's range must be a plain range, its values must fit it, sections
 * must not overlap, and calculation and output sections hold formulas, never typed numbers
 * (a number there is a hard-coded input, which belongs in an input section).
 */
export function buildSheetProblems(input: Record<string, unknown>): string[] {
  const errors: string[] = []
  if (typeof input.sheet !== 'string' || !SHEET_NAME.test(input.sheet) || input.sheet.trim() !== input.sheet) {
    errors.push('sheet must be a sheet name of 1-31 characters without \\ / ? * [ ] : and without leading or trailing spaces.')
  }
  const sections = Array.isArray(input.sections) ? input.sections as Array<Record<string, unknown>> : []
  if (!sections.length) errors.push('sections must list at least one section.')
  if (sections.length > MAX_SECTIONS) errors.push(`At most ${MAX_SECTIONS} sections per call; split the sheet into several build_sheet calls.`)
  const boxes: Array<Box & { index: number }> = []
  let total = 0
  sections.forEach((section, i) => {
    const path = `sections[${i}]`
    const box = localRange(section.range)
    if (!box) {
      errors.push(`${path}.range "${String(section.range)}" must be a range on this sheet such as "B3:D9" (no sheet name).`)
      return
    }
    const values = Array.isArray(section.values) ? section.values as unknown[][] : []
    if (!values.length || values.some((row) => !Array.isArray(row) || !row.length)) {
      errors.push(`${path}.values must have at least one row and one column.`)
      return
    }
    const height = values.length
    const width = Math.max(...values.map((row) => row.length))
    const single = box.startRow === box.endRow && box.startColumn === box.endColumn
    if (!single && (box.endRow - box.startRow + 1 !== height || box.endColumn - box.startColumn + 1 !== width)) {
      errors.push(`${path}.values is ${height}×${width} but ${String(section.range)} is ${box.endRow - box.startRow + 1}×${box.endColumn - box.startColumn + 1}.`)
      return
    }
    const target = { ...box, endRow: box.startRow + height - 1, endColumn: box.startColumn + width - 1, index: i }
    total += height * width
    for (const other of boxes) {
      if (other.startRow <= target.endRow && target.startRow <= other.endRow && other.startColumn <= target.endColumn && target.startColumn <= other.endColumn) {
        errors.push(`${path} (${String(section.range)}) overlaps sections[${other.index}].`)
      }
    }
    boxes.push(target)
    checkFormat(section.number_format, `${path}.number_format`, errors)
    const role = section.role as string
    values.forEach((row, r) => row.forEach((value, c) => {
      const at = address(target.startRow + r, target.startColumn + c)
      if ((role === 'calculation' || role === 'output') && (typeof value === 'number' || typeof value === 'boolean')) {
        errors.push(`${path} is a ${role} section but ${at} holds the constant ${String(value)}. Calculations must be formulas: put the number in an input section and refer to it.`)
      }
      if (typeof value === 'string' && value.startsWith('=') && value.length > 8000) errors.push(`${path}: the formula in ${at} is longer than 8,000 characters.`)
    }))
  })
  if (total > MAX_BUILD_CELLS) errors.push(`At most ${MAX_BUILD_CELLS} cells per build_sheet call (this one has ${total}).`)
  checkWidths(input.column_widths, 'column_widths', errors)
  checkFreeze(input.freeze, 'freeze', errors)
  const names = input.names
  if (names !== undefined) {
    if (!Array.isArray(names) || names.length > 50) errors.push('names must be a list of at most 50 entries.')
    else {
      const seen = new Set<string>()
      names.forEach((entry: { name?: unknown; cell?: unknown; comment?: unknown }, i) => {
        checkName(entry?.name, `names[${i}].name`, errors)
        if (typeof entry?.name === 'string') {
          if (seen.has(entry.name.toLowerCase())) errors.push(`names[${i}].name "${entry.name}" is listed twice.`)
          seen.add(entry.name.toLowerCase())
        }
        if (!localRange(entry?.cell)) errors.push(`names[${i}].cell must be a cell or range on this sheet such as "C4".`)
        if (entry?.comment !== undefined && (typeof entry.comment !== 'string' || entry.comment.length > 255)) errors.push(`names[${i}].comment must be text of at most 255 characters.`)
      })
    }
  }
  const chart = input.chart as { range?: unknown; title?: unknown } | undefined
  if (chart !== undefined) {
    if (!localRange(chart?.range) || !String(chart.range).includes(':')) errors.push('chart.range must be a range on this sheet such as "A10:F12" (labels in the first row or column).')
    if (chart?.title !== undefined && (typeof chart.title !== 'string' || chart.title.length > 120)) errors.push('chart.title must be text of at most 120 characters.')
  }
  return errors
}

export function columnWidthProblems(input: Record<string, unknown>): string[] {
  const errors: string[] = []
  if (!Array.isArray(input.columns) || !input.columns.length) errors.push('columns must list at least one column.')
  else checkWidths(input.columns, 'columns', errors)
  return errors
}

export function freezeProblems(input: Record<string, unknown>): string[] {
  const errors: string[] = []
  checkFreeze(input, 'input', errors)
  return errors
}

export function fixFormulaProblems(input: Record<string, unknown>): string[] {
  const errors: string[] = []
  const cell = typeof input.cell === 'string' ? input.cell.split('!').pop()!.trim() : ''
  if (!CELL_REF.test(cell)) errors.push('cell must be one cell such as "C7" or "Model!C7".')
  if (typeof input.formula !== 'string' || !input.formula.trim().startsWith('=') || input.formula.length > 8000) errors.push('formula must be the full new formula, starting with "=" (at most 8,000 characters).')
  if (input.clear !== undefined) {
    const box = localRange(typeof input.clear === 'string' ? input.clear.split('!').pop()!.trim() : '')
    if (!box) errors.push('clear must be a range such as "D2:D9" (the cells to empty, e.g. what blocks a spill).')
    else if ((box.endRow - box.startRow + 1) * (box.endColumn - box.startColumn + 1) > 400) errors.push('clear may empty at most 400 cells.')
  }
  if (typeof input.explanation !== 'string' || !input.explanation.trim() || input.explanation.length > 600) errors.push('explanation must say in one or two sentences what was wrong and how the new formula fixes it (at most 600 characters).')
  return errors
}

export function cellStyleProblems(input: Record<string, unknown>, styleNames: readonly string[]): string[] {
  if (typeof input.style === 'string' && styleNames.some((name) => name.toLowerCase() === String(input.style).trim().toLowerCase())) return []
  return [`style must be one of the cell styles: ${styleNames.join(', ')}.`]
}

/** The semantic problems of a tool input; empty for tools without extra rules. */
export function semanticProblems(tool: string, input: Record<string, unknown>, styleNames: readonly string[] = []): string[] {
  switch (tool) {
    case 'build_sheet': return buildSheetProblems(input)
    case 'set_column_widths': return columnWidthProblems(input)
    case 'freeze_panes': return freezeProblems(input)
    case 'fix_formula': return fixFormulaProblems(input)
    case 'apply_cell_style': return cellStyleProblems(input, styleNames)
    default: return []
  }
}
