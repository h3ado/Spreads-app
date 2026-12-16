/**
 * Context the app gathers in code before a guided action calls the model, so the
 * model starts from facts rather than spending tool calls (and tokens) finding them:
 *
 *  - for "Fix this error": the formula, its value, the error-checking rule's reading
 *    of the error, the direct precedents with their values and types, and per error
 *    type a deterministic probe (zero or blank divisors, whether a lookup key exists,
 *    unknown functions, the size of a spill and what blocks it, circular references);
 *  - for "Formula from a description": the headers and a few sample rows of the data
 *    around the target cell, bounded in rows and columns.
 *
 * Everything is read through the tools' own helpers and the engine's evaluator;
 * nothing is written.
 */
import type { FWorksheet } from '@univerjs/sheets/facade'
import { createChecker } from '../../audit/errors/rules'
import { parseFormula, type Node, walk } from '../../audit/formula/parse'
import { DEFAULT_RULES, type RuleId } from '../../audit/store'
import { cellAddress, columnLetters, quoteSheet } from '../a1'
import { promptJson } from '../prompt-safe'
import { circularOf, evaluateIn, injectorOf, precedentEdges, scalarOf } from '../tools/engine'
import { checkFormula, supportedFunctionNames } from '../tools/functions'
import type { ToolContext } from '../tools/read'
import { activeWorkbook, type CellScalar, readCell, resolveRange, spillsOf, ToolError, usedRange } from '../tools/workbook'

export const ERROR_CODES = ['#N/A', '#REF!', '#VALUE!', '#DIV/0!', '#NAME?', '#NUM!', '#SPILL!', '#NULL!', '#CALC!'] as const
const ERROR = /^#(?:N\/A|NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|SPILL!|CALC!)$/i

const MAX_PRECEDENT_RANGES = 12
const MAX_CELLS_PER_RANGE = 12
const MAX_TEXT = 80

type CellType = 'number' | 'text' | 'number stored as text' | 'boolean' | 'blank' | 'error'

function typeOf(value: CellScalar): CellType {
  if (value === null || value === '') return 'blank'
  if (typeof value === 'number') return 'number'
  if (typeof value === 'boolean') return 'boolean'
  if (ERROR.test(value)) return 'error'
  return /^\s*[-+]?[$€£]?\s*[\d,]*\.?\d+\s*%?\s*$/.test(value) ? 'number stored as text' : 'text'
}

const clip = (value: CellScalar): CellScalar => (typeof value === 'string' && value.length > MAX_TEXT ? `${value.slice(0, MAX_TEXT)}…` : value)

/** What a cell shows when that is an error worth fixing: the error code, "circular", or null. */
export function cellProblem(ctx: ToolContext, sheet: FWorksheet, row: number, column: number): string | null {
  const cell = readCell(sheet, row, column, spillsOf(ctx.univerAPI, sheet))
  if (typeof cell.value === 'string' && ERROR.test(cell.value.trim())) return cell.value.trim().toUpperCase()
  if (cell.formula) {
    try {
      if (circularOf(ctx).some((c) => c.sheetId === sheet.getSheetId() && c.row === row && c.column === column)) return 'circular'
    } catch {
      return null
    }
  }
  return null
}

function argText(formula: string, node: Node | null | undefined): string | null {
  return node ? formula.slice(node.start, node.end) : null
}

/** The lookup calls of a formula with their lookup value and lookup range text. */
function lookups(formula: string): Array<{ fn: string; value: string; range: string }> {
  const out: Array<{ fn: string; value: string; range: string }> = []
  let tree: Node
  try {
    tree = parseFormula(formula)
  } catch {
    return out
  }
  walk(tree, (node) => {
    if (node.kind !== 'call') return
    const fn = node.name.toUpperCase().replace(/^_XLFN\./, '')
    const value = argText(formula, node.args[0])
    if (!value) return
    if (fn === 'XLOOKUP' || fn === 'MATCH' || fn === 'XMATCH') {
      const range = argText(formula, node.args[1])
      if (range) out.push({ fn, value, range })
    } else if (fn === 'VLOOKUP' || fn === 'HLOOKUP') {
      const table = argText(formula, node.args[1])
      if (table) out.push({ fn, value, range: fn === 'VLOOKUP' ? `INDEX(${table},0,1)` : `INDEX(${table},1,0)` })
    }
  })
  return out
}

/**
 * The deterministic part of "Fix this error": everything the model needs to propose a fix
 * for one cell, as a JSON block for the first message. Throws ToolError when the cell is
 * not showing an error.
 */
export async function gatherErrorContext(ctx: ToolContext, ref: string): Promise<{ cell: string; problem: string; block: string }> {
  const { sheet, range } = resolveRange(ctx.univerAPI, ref)
  const row = range.startRow
  const column = range.startColumn
  const sheetId = sheet.getSheetId()
  const where = `${quoteSheet(sheet.getSheetName())}!${cellAddress(row, column)}`
  const problem = cellProblem(ctx, sheet, row, column)
  if (!problem) throw new ToolError(`${where} does not show an error.`)
  const spills = spillsOf(ctx.univerAPI, sheet)
  const cell = readCell(sheet, row, column, spills)
  const formula = cell.formula
  const context: Record<string, unknown> = { cell: where, formula, value: cell.value, error: problem }
  const causes: string[] = []

  // The error-checking rule's reading of the error (the same text as the corner-triangle dialog).
  if (problem !== 'circular') {
    const enabled = Object.fromEntries(Object.keys(DEFAULT_RULES).map((id) => [id, id === 'errorValue'])) as Record<RuleId, boolean>
    const issue = createChecker({
      rowCount: sheet.getSheet().getRowCount(),
      columnCount: sheet.getSheet().getColumnCount(),
      cell: (r, c) => (r === row && c === column ? { value: cell.value, formula, text: false } : null),
      protection: null,
      tables: [],
    }, enabled).check(row, column)
    if (issue) context.error_check = `${issue.title}: ${issue.detail}`
  }
  if (!formula) {
    context.note = 'The cell holds the error as a typed value, not a formula.'
    return { cell: where, problem, block: `<error_context>\n${promptJson(context)}\n</error_context>` }
  }

  // Direct precedents with values and types.
  const names = activeWorkbook(ctx.univerAPI).getSheets()
  const nameOf = new Map(names.map((s) => [s.getSheetId(), s]))
  const { edges } = await precedentEdges(ctx, [{ sheetId, row, column }], 200)
  const precedentCells: Array<{ at: string; value: CellScalar; type: CellType }> = []
  const precedents = edges.slice(0, MAX_PRECEDENT_RANGES).map(({ from }) => {
    const on = nameOf.get(from.sheetId) ?? sheet
    const onSpills = spillsOf(ctx.univerAPI, on)
    const used = usedRange(ctx.univerAPI, on)
    const endRow = used ? Math.min(from.endRow, Math.max(used.endRow, from.startRow)) : from.startRow
    const endColumn = used ? Math.min(from.endColumn, Math.max(used.endColumn, from.startColumn)) : from.startColumn
    const cells: Array<[string, CellScalar, CellType]> = []
    const counts: Partial<Record<CellType, number>> = {}
    let total = 0
    for (let r = from.startRow; r <= endRow; r++) {
      for (let c = from.startColumn; c <= endColumn; c++) {
        total++
        const value = readCell(on, r, c, onSpills).value
        const type = typeOf(value)
        counts[type] = (counts[type] ?? 0) + 1
        const at = `${on.getSheetId() === sheetId ? '' : `${quoteSheet(on.getSheetName())}!`}${cellAddress(r, c)}`
        if (cells.length < MAX_CELLS_PER_RANGE) cells.push([at, clip(value), type])
        if (precedentCells.length < 400) precedentCells.push({ at, value, type })
        if (total > 5000) break
      }
      if (total > 5000) break
    }
    const a = cellAddress(from.startRow, from.startColumn)
    const b = cellAddress(from.endRow, from.endColumn)
    return { range: `${quoteSheet(on.getSheetName())}!${a === b ? a : `${a}:${b}`}`, cells, ...(total > cells.length ? { cells_in_range: total, types: counts } : {}) }
  })
  context.precedents = precedents
  if (edges.length > MAX_PRECEDENT_RANGES) context.more_precedents = edges.length - MAX_PRECEDENT_RANGES

  // Probes per error type.
  const anchor = { sheetId, row, column }
  switch (problem) {
    case '#DIV/0!': {
      const zeros = precedentCells.filter((p) => p.value === 0 || p.type === 'blank').slice(0, 10).map((p) => `${p.at} is ${p.type === 'blank' ? 'blank' : '0'}`)
      causes.push(zeros.length ? `Possible zero divisors: ${zeros.join(', ')}.` : 'No precedent is 0 or blank; the divisor is calculated inside the formula or comes from an empty range (AVERAGE of nothing).')
      break
    }
    case '#N/A': {
      for (const lookup of lookups(formula).slice(0, 3)) {
        const [value, count, trimmed] = await evaluateIn(ctx, anchor, [lookup.value, `COUNTIF(${lookup.range},${lookup.value})`, `COUNTIF(${lookup.range},TRIM(${lookup.value}))`])
        const key = value && value.type !== 'array' && value.type !== 'lambda' ? scalarOf(value) : null
        const found = count?.type === 'number' ? count.value : null
        if (found === 0) {
          const trimNote = trimmed?.type === 'number' && trimmed.value > 0 ? ' It is found after trimming spaces, so the key has extra spaces.' : ''
          causes.push(`${lookup.fn}: the lookup value ${JSON.stringify(key)} (${lookup.value}) is not in ${lookup.range.replace(/^INDEX\((.*),[01],[01]\)$/, 'the first column/row of $1')}.${trimNote}`)
        } else if (found !== null) {
          causes.push(`${lookup.fn}: the lookup value ${JSON.stringify(key)} (${lookup.value}) occurs ${found} time(s) in ${lookup.range}; check the match type and the return range.`)
        }
      }
      if (!causes.length) causes.push('No lookup with a missing key was found; a precedent may itself be #N/A.')
      break
    }
    case '#NAME?': {
      const supported = supportedFunctionNames(injectorOf(ctx))
      const check = checkFormula(formula, supported, activeWorkbook(ctx.univerAPI).getDefinedNames().map((n) => n.getName()))
      if (check.syntax) causes.push(`The formula does not parse: ${check.syntax}`)
      if (check.unknown.length) causes.push(`Unknown function(s): ${check.unknown.join(', ')}.`)
      if (!causes.length) causes.push('Every function is known: look for a misspelt defined name or text missing its quotes.')
      break
    }
    case '#REF!': {
      causes.push(/#REF!/i.test(formula) ? 'The formula text contains #REF!: a cell or range it used was deleted. Rebuild the reference from the surrounding formulas.' : 'A reference points outside the sheet (OFFSET/INDEX beyond the edge) or to a sheet that no longer exists.')
      break
    }
    case '#VALUE!': {
      const text = precedentCells.filter((p) => p.type === 'text' || p.type === 'number stored as text').slice(0, 10).map((p) => `${p.at} (${p.type}: ${JSON.stringify(clip(p.value))})`)
      causes.push(text.length ? `Text where numbers are expected: ${text.join(', ')}.` : 'No text precedent found; an argument has the wrong type or shape (a range where one value is expected).')
      break
    }
    case '#SPILL!': {
      const [result] = await evaluateIn(ctx, anchor, [formula.replace(/^=/, '')])
      if (result?.type === 'array') {
        const model = sheet.getSheet()
        const endRow = row + result.rows - 1
        const endColumn = column + result.columns - 1
        const blockers: string[] = []
        for (let r = row; r <= Math.min(endRow, model.getRowCount() - 1) && blockers.length < 20; r++) {
          for (let c = column; c <= Math.min(endColumn, model.getColumnCount() - 1) && blockers.length < 20; c++) {
            if (r === row && c === column) continue
            const raw = model.getCellRaw(r, c)
            if (raw && ((raw.v !== undefined && raw.v !== null && raw.v !== '') || raw.f || raw.si)) blockers.push(`${cellAddress(r, c)}=${JSON.stringify(clip(readCell(sheet, r, c).formula ?? readCell(sheet, r, c).value))}`)
          }
        }
        context.spill = {
          size: `${result.rows}×${result.columns}`,
          area: `${cellAddress(row, column)}:${cellAddress(endRow, endColumn)}`,
          blockers,
          off_sheet: endRow >= model.getRowCount() || endColumn >= model.getColumnCount(),
        }
        causes.push(blockers.length ? `The result needs ${result.rows}×${result.columns} cells but ${blockers.length} cell(s) in the way are not empty: ${blockers.slice(0, 5).join(', ')}.` : 'The spill area is empty now; the area may run off the sheet or overlap a merged cell or table.')
      } else causes.push('The formula no longer returns an array when evaluated on its own.')
      break
    }
    case 'circular': {
      const loop = circularOf(ctx).slice(0, 20).map((c) => `${quoteSheet(nameOf.get(c.sheetId)?.getSheetName() ?? c.sheetId)}!${cellAddress(c.row, c.column)}`)
      causes.push(`The cell is part of a circular reference: ${loop.join(', ')}. Break the loop (usually a total that includes itself or a range that covers the formula's own cell).`)
      break
    }
    default:
      causes.push('Step through the formula: an argument is out of range or of the wrong kind.')
  }
  context.likely_cause = causes
  return { cell: where, problem, block: `<error_context>\n${promptJson(context)}\n</error_context>` }
}

// ------------------------------------------------------------------ formula from a description

const CONTEXT_COLUMNS = 26
const SAMPLE_ROWS = 5
const REGION_ROWS = 5000

interface Region { startRow: number; endRow: number; startColumn: number; endColumn: number }

/**
 * The block of data the target cell belongs to or sits next to (Excel's "current region"):
 * seeded by the target or the nearest filled cell to its left or above, then grown while a
 * neighbouring row or column holds anything. Null on an empty sheet or with nothing near.
 */
export function dataRegion(sheet: FWorksheet, row: number, column: number, spills = undefined as ReturnType<typeof spillsOf>): Region | null {
  const filled = (r: number, c: number) => r >= 0 && c >= 0 && readCell(sheet, r, c, spills).value !== null
  let seed: { row: number; column: number } | null = filled(row, column) ? { row, column } : null
  for (let d = 1; !seed && d <= 6; d++) {
    if (filled(row, column - d)) seed = { row, column: column - d }
    else if (filled(row - d, column)) seed = { row: row - d, column }
  }
  if (!seed) return null
  const model = sheet.getSheet()
  const region: Region = { startRow: seed.row, endRow: seed.row, startColumn: seed.column, endColumn: seed.column }
  const rowHas = (r: number) => {
    if (r < 0 || r >= model.getRowCount()) return false
    for (let c = Math.max(0, region.startColumn - 1); c <= region.endColumn + 1; c++) if (filled(r, c)) return true
    return false
  }
  const columnHas = (c: number) => {
    if (c < 0 || c >= model.getColumnCount()) return false
    for (let r = Math.max(0, region.startRow - 1); r <= region.endRow + 1; r++) if (filled(r, c)) return true
    return false
  }
  for (let grown = true; grown;) {
    grown = false
    if (region.endRow - region.startRow < REGION_ROWS && rowHas(region.startRow - 1)) (region.startRow--, grown = true)
    if (region.endRow - region.startRow < REGION_ROWS && rowHas(region.endRow + 1)) (region.endRow++, grown = true)
    if (region.endColumn - region.startColumn < CONTEXT_COLUMNS * 2 && columnHas(region.startColumn - 1)) (region.startColumn--, grown = true)
    if (region.endColumn - region.startColumn < CONTEXT_COLUMNS * 2 && columnHas(region.endColumn + 1)) (region.endColumn++, grown = true)
  }
  return region
}

/**
 * Bounded context for "Formula from a description": the data block next to the target (its
 * header row, each column's data range, type and first values, a few sample rows) and the
 * labels right around the target cell.
 */
export function gatherFormulaContext(ctx: ToolContext, target: { sheet: FWorksheet; row: number; column: number }): string {
  const { sheet, row, column } = target
  const spills = spillsOf(ctx.univerAPI, sheet)
  const used = usedRange(ctx.univerAPI, sheet)
  const region = used ? dataRegion(sheet, row, column, spills) ?? used : null
  const context: Record<string, unknown> = { sheet: sheet.getSheetName(), target: cellAddress(row, column), used_range: used ? `A1:${cellAddress(used.endRow, used.endColumn)}` : null }
  if (region) {
    const firstColumn = region.startColumn
    const lastColumn = Math.min(region.endColumn, firstColumn + CONTEXT_COLUMNS - 1)
    context.data_region = `${cellAddress(region.startRow, region.startColumn)}:${cellAddress(region.endRow, region.endColumn)}`
    // The header row: the first of the region's top rows with two or more text cells.
    let header = -1
    for (let r = region.startRow; r <= Math.min(region.endRow, region.startRow + 10) && header < 0; r++) {
      let texts = 0
      for (let c = firstColumn; c <= lastColumn; c++) if (typeof readCell(sheet, r, c, spills).value === 'string') texts++
      if (texts >= 2) header = r
    }
    const top = header >= 0 ? header + 1 : region.startRow
    const columns: Array<Record<string, unknown>> = []
    for (let c = firstColumn; c <= lastColumn; c++) {
      const title = header >= 0 ? readCell(sheet, header, c, spills).value : null
      let last = -1
      for (let r = region.endRow; r >= top; r--) {
        if (readCell(sheet, r, c, spills).value !== null) {
          last = r
          break
        }
      }
      const samples: CellScalar[] = []
      let kind: string | null = null
      for (let r = top; r <= Math.min(region.endRow, top + SAMPLE_ROWS - 1); r++) {
        const cell = readCell(sheet, r, c, spills)
        samples.push(clip(cell.value))
        if (kind === null && cell.value !== null) kind = typeof cell.value === 'number' ? (cell.format && /[dy]/i.test(cell.format) ? 'date' : 'number') : typeof cell.value
      }
      if (title === null && last < 0) continue
      columns.push({ column: columnLetters(c), header: clip(title), ...(last >= top ? { data: `${columnLetters(c)}${top + 1}:${columnLetters(c)}${last + 1}`, type: kind, first_values: samples } : {}) })
    }
    context.header_row = header >= 0 ? header + 1 : null
    context.columns = columns
    if (region.endColumn > lastColumn) context.note = `Only the first ${CONTEXT_COLUMNS} columns of the region are described.`
  }
  // What is right around the target: its row label, the heading above it.
  const near: Array<[string, CellScalar]> = []
  for (let r = Math.max(0, row - 3); r <= row + 3; r++) {
    for (let c = Math.max(0, column - 3); c <= column + 3; c++) {
      const value = readCell(sheet, r, c, spills).value
      if (value !== null && near.length < 49) near.push([cellAddress(r, c), clip(value)])
    }
  }
  context.near_target = near
  return `<sheet_context>\n${promptJson(context)}\n</sheet_context>`
}

