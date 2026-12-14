/**
 * summarize_model: the shape of a workbook's calculation in one compact result, so
 * Claude can explain or check a model without reading every cell.
 *
 *  - inputs: constant cells that formulas read (grouped into blocks, with row labels);
 *  - outputs: formula cells that no formula reads (the model's results);
 *  - flows: how many references cross from one sheet to another;
 *  - defined names, spreadsheet test results, cells showing errors, circular references.
 *
 * Everything comes from the engine's reference graph (src/audit), not from formula
 * text. Every list is capped; counts are always complete.
 */
import { cellAddress, quoteSheet } from '../a1'
import { checksApi, plainResults } from '../../checks/current'
import type { GraphCell, GraphRange } from '../../audit/graph'
import type { ToolContext } from './read'
import { circularOf, formulasOn, precedentEdges } from './engine'
import { activeWorkbook, type CellScalar, readCell, sheetByName, spillsOf, usedRange } from './workbook'
import type { FWorksheet } from '@univerjs/sheets/facade'

const MAX_BLOCKS = 30
const MAX_OUTPUTS = 40
const MAX_ERRORS = 30
const MAX_NAMES = 50
const MAX_FLOWS = 30
/** Cells looked at while expanding precedent ranges, in total. */
const MAX_VISITS = 300_000
const MAX_LABEL = 60

const ERROR = /^#(?:N\/A|NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|SPILL!|CALC!|CYCLE!|GETTING_DATA)/

const key = (sheetId: string, row: number, column: number) => `${sheetId}!${row},${column}`

function clip(text: string): string {
  return text.length > MAX_LABEL ? `${text.slice(0, MAX_LABEL)}…` : text
}

/** The nearest text to the left of a cell in its row: the line item's label. */
export function rowLabel(sheet: FWorksheet, row: number, column: number): string | null {
  for (let c = column - 1; c >= 0 && c >= column - 12; c--) {
    const value = readCell(sheet, row, c).value
    if (typeof value === 'string' && value.trim() && !ERROR.test(value)) return clip(value.trim())
  }
  return null
}

/** The nearest text above a cell in its column: the column's heading (a period, a field). */
export function columnHeading(sheet: FWorksheet, row: number, column: number): string | null {
  for (let r = row - 1; r >= 0 && r >= row - 40; r--) {
    const value = readCell(sheet, r, column).value
    if (typeof value === 'string' && value.trim() && !ERROR.test(value)) return clip(value.trim())
  }
  return null
}

interface Block {
  sheetId: string
  column: number
  startRow: number
  endRow: number
}

/** Groups cells into vertical runs per column, in reading order. */
function blocksOf(cells: GraphCell[]): Block[] {
  const sorted = [...cells].sort((a, b) => (a.sheetId === b.sheetId ? a.column - b.column || a.row - b.row : 0))
  const blocks: Block[] = []
  for (const cell of sorted) {
    const last = blocks[blocks.length - 1]
    if (last && last.sheetId === cell.sheetId && last.column === cell.column && last.endRow === cell.row - 1) last.endRow = cell.row
    else blocks.push({ sheetId: cell.sheetId, column: cell.column, startRow: cell.row, endRow: cell.row })
  }
  return blocks
}

export async function summarizeModel(ctx: ToolContext, input: Record<string, unknown>) {
  const workbook = activeWorkbook(ctx.univerAPI)
  const sheets = workbook.getSheets()
  const nameOf = new Map(sheets.map((s) => [s.getSheetId(), s.getSheetName()]))
  const sheetOf = new Map(sheets.map((s) => [s.getSheetId(), s]))
  const scope = typeof input.sheet === 'string' && input.sheet ? sheetByName(ctx.univerAPI, input.sheet).getSheetId() : null
  const inScope = (sheetId: string) => !scope || scope === sheetId
  const where = (cell: GraphCell) => `${quoteSheet(nameOf.get(cell.sheetId) ?? cell.sheetId)}!${cellAddress(cell.row, cell.column)}`

  // Formula cells of every sheet: flows into the scoped sheet can start anywhere.
  const formulas: GraphCell[] = []
  for (const sheet of sheets) {
    const model = sheet.getSheet()
    formulas.push(...await formulasOn(ctx, sheet.getSheetId(), model.getRowCount(), model.getColumnCount()))
  }
  const formulaKeys = new Set(formulas.map((f) => key(f.sheetId, f.row, f.column)))
  const { edges, truncated: edgesTruncated } = await precedentEdges(ctx, formulas)

  const spills = new Map(sheets.map((s) => [s.getSheetId(), spillsOf(ctx.univerAPI, s)]))
  const used = new Map(sheets.map((s) => [s.getSheetId(), usedRange(ctx.univerAPI, s)]))
  const read = new Set<string>()
  const inputs = new Map<string, GraphCell>()
  const flows = new Map<string, { from: string; to: string; references: number; example: string }>()
  let visits = 0
  let visitsCapped = false
  for (const { from, to } of edges) {
    if (from.sheetId !== to.sheetId) {
      const id = `${from.sheetId}>${to.sheetId}`
      const flow = flows.get(id) ?? { from: nameOf.get(from.sheetId) ?? from.sheetId, to: nameOf.get(to.sheetId) ?? to.sheetId, references: 0, example: '' }
      if (!flow.example) flow.example = `${where(to)} reads ${rangeText(nameOf, from)}`
      flow.references++
      flows.set(id, flow)
    }
    const sheet = sheetOf.get(from.sheetId)
    const bounds = used.get(from.sheetId)
    if (!sheet || !bounds) continue
    const endRow = Math.min(from.endRow, bounds.endRow)
    const endColumn = Math.min(from.endColumn, bounds.endColumn)
    for (let row = from.startRow; row <= endRow && !visitsCapped; row++) {
      for (let column = from.startColumn; column <= endColumn; column++) {
        if (++visits > MAX_VISITS) {
          visitsCapped = true
          break
        }
        const k = key(from.sheetId, row, column)
        read.add(k)
        if (formulaKeys.has(k) || inputs.has(k)) continue
        const cell = readCell(sheet, row, column, spills.get(from.sheetId))
        if (cell.value !== null && !cell.formula) inputs.set(k, { sheetId: from.sheetId, row, column })
      }
    }
  }

  const scopedInputs = [...inputs.values()].filter((c) => inScope(c.sheetId))
  const inputBlocks = blocksOf(scopedInputs).slice(0, MAX_BLOCKS).map((block) => {
    const sheet = sheetOf.get(block.sheetId)!
    const range: GraphRange = { sheetId: block.sheetId, startRow: block.startRow, endRow: block.endRow, startColumn: block.column, endColumn: block.column }
    const cells: Array<[string, string | null, CellScalar]> = []
    for (let row = block.startRow; row <= block.endRow && cells.length < 8; row++) {
      cells.push([cellAddress(row, block.column), rowLabel(sheet, row, block.column), readCell(sheet, row, block.column, spills.get(block.sheetId)).value])
    }
    return {
      range: rangeText(nameOf, range),
      heading: columnHeading(sheet, block.startRow, block.column),
      count: block.endRow - block.startRow + 1,
      cells,
      ...(block.endRow - block.startRow + 1 > cells.length ? { more: block.endRow - block.startRow + 1 - cells.length } : {}),
    }
  })

  const outputs = formulas.filter((f) => inScope(f.sheetId) && !read.has(key(f.sheetId, f.row, f.column)))
  const outputBlocks = blocksOf(outputs)
  const outputList = outputBlocks.slice(0, MAX_OUTPUTS).map((block) => {
    const sheet = sheetOf.get(block.sheetId)!
    const first = readCell(sheet, block.startRow, block.column, spills.get(block.sheetId))
    const range: GraphRange = { sheetId: block.sheetId, startRow: block.startRow, endRow: block.endRow, startColumn: block.column, endColumn: block.column }
    return {
      cells: rangeText(nameOf, range),
      label: rowLabel(sheet, block.startRow, block.column),
      heading: columnHeading(sheet, block.startRow, block.column),
      formula: first.formula,
      value: first.value,
      ...(block.endRow > block.startRow ? { count: block.endRow - block.startRow + 1 } : {}),
    }
  })

  const errors: Array<[string, CellScalar, string | null]> = []
  let errorCount = 0
  for (const cell of formulas) {
    if (!inScope(cell.sheetId)) continue
    const read = readCell(sheetOf.get(cell.sheetId)!, cell.row, cell.column, spills.get(cell.sheetId))
    if (typeof read.value === 'string' && ERROR.test(read.value)) {
      errorCount++
      if (errors.length < MAX_ERRORS) errors.push([where(cell), read.value, read.formula])
    }
  }

  const summary = sheets.filter((s) => inScope(s.getSheetId())).map((sheet) => {
    const id = sheet.getSheetId()
    const bounds = used.get(id)
    return {
      name: sheet.getSheetName(),
      used_range: bounds ? `${cellAddress(bounds.startRow, bounds.startColumn)}:${cellAddress(bounds.endRow, bounds.endColumn)}` : null,
      formulas: formulas.filter((f) => f.sheetId === id).length,
      inputs: scopedInputs.filter((c) => c.sheetId === id).length,
      outputs: outputs.filter((c) => c.sheetId === id).length,
    }
  })

  const names = workbook.getDefinedNames().slice(0, MAX_NAMES).map((name) => ({ name: name.getName(), refers_to: name.getFormulaOrRefString() }))
  const checks = checksApi()
  let tests: unknown = null
  if (checks) {
    const plain = plainResults(checks.results(), (id) => nameOf.get(id) ?? id)
    if (plain.tests.length) {
      tests = { passed: plain.passed, failed: plain.failed, failing: plain.tests.filter((t) => t.status === 'fail' || t.status === 'invalid').slice(0, 20).map((t) => ({ name: t.name, cells: t.cells.slice(0, 5) })) }
    }
  }
  const circular = circularOf(ctx).filter((c) => inScope(c.sheetId)).slice(0, 20).map(where)

  return {
    scope: scope ? nameOf.get(scope) : 'workbook',
    sheets: summary,
    inputs: { count: scopedInputs.length, blocks: inputBlocks, ...(blocksOf(scopedInputs).length > MAX_BLOCKS ? { more_blocks: blocksOf(scopedInputs).length - MAX_BLOCKS } : {}) },
    outputs: { count: outputs.length, cells: outputList, ...(outputBlocks.length > MAX_OUTPUTS ? { more_blocks: outputBlocks.length - MAX_OUTPUTS } : {}) },
    flows: [...flows.values()].filter((f) => !scope || f.to === nameOf.get(scope) || f.from === nameOf.get(scope)).sort((a, b) => b.references - a.references).slice(0, MAX_FLOWS),
    names,
    tests,
    errors: { count: errorCount, cells: errors },
    circular,
    layout: 'inputs.cells: [address, row label, value]; errors.cells: [cell, error, formula]',
    ...(edgesTruncated || visitsCapped ? { note: 'The workbook is large: some precedent ranges were not expanded, so input counts are a lower bound.' } : {}),
  }
}

function rangeText(names: Map<string, string>, range: GraphRange): string {
  const a = cellAddress(range.startRow, range.startColumn)
  const b = cellAddress(range.endRow, range.endColumn)
  return `${quoteSheet(names.get(range.sheetId) ?? range.sheetId)}!${a === b ? a : `${a}:${b}`}`
}
