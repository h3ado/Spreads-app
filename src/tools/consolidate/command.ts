import type { ICellData } from '@univerjs/presets'
import { columnName, type Grid, parseRect, quoteSheet, type Rect } from '../shared/cells'
import { requireTarget, type ToolContext } from '../shared/context'
import { type CellMatrix, clampRect, fail, formulaCell, readGrid, select, selectionOf, setCells, type Target, targetOf, transaction, valueCell } from '../shared/sheet'
import { outlineOf } from '../outline/command'
import { mapLevels, reconcile } from '../outline/logic'
import { isRawHidden, setHidden } from '../shared/sheet'
import { consolidate, CONSOLIDATE_FUNCTIONS, type ConsolidateFunction, type Contribution, linkedLayout } from './logic'

export interface ConsolidateRequest {
  /** Source ranges, e.g. `Sheet1!A1:C9`. A reference without a sheet name is on the active sheet. */
  sources: string[]
  function?: ConsolidateFunction
  topRow?: boolean
  leftColumn?: boolean
  /** Top-left cell of the result on the active sheet. Defaults to the active cell. */
  destination?: string
  /** Write formulas that reference the sources, with the detail rows grouped under each total. */
  links?: boolean
}

export interface ConsolidateOutcome {
  range: Rect
  rows: number
  columns: number
}

interface Source {
  target: Target
  rect: Rect
  grid: Grid
}

function absolute(source: Source, cell: Contribution): string {
  const address = `$${columnName(source.rect.startColumn + cell.column)}$${source.rect.startRow + cell.row + 1}`
  return `${quoteSheet(source.target.sheet.getName())}!${address}`
}

export async function consolidateRanges(context: ToolContext, request: ConsolidateRequest): Promise<ConsolidateOutcome> {
  const target = requireTarget(context)
  const references = request.sources.map((text) => text.trim()).filter((text) => text !== '')
  if (!references.length) fail('Add at least one range to consolidate.')
  const sources: Source[] = references.map((reference) => {
    const parsed = parseRect(reference) ?? fail(`"${reference}" is not a valid range.`)
    const sourceTarget = parsed.sheet === undefined ? target : targetOf(context.engine, parsed.sheet) ?? fail(`There is no sheet named "${parsed.sheet}".`)
    const rect = clampRect(sourceTarget.sheet, parsed) ?? fail(`"${reference}" is outside its sheet.`)
    return { target: sourceTarget, rect, grid: readGrid(sourceTarget.sheet, rect) }
  })

  let origin = selectionOf(context.engine) ?? fail('Select the cell where the result should go.')
  if (request.destination?.trim()) {
    const parsed = parseRect(request.destination) ?? fail(`"${request.destination}" is not a valid destination cell.`)
    if (parsed.sheet !== undefined && parsed.sheet.toLowerCase() !== target.sheet.getName().toLowerCase()) fail('The destination must be on the sheet in view.')
    origin = parsed
  }

  const fn = CONSOLIDATE_FUNCTIONS.find((f) => f.id === (request.function ?? 'sum')) ?? CONSOLIDATE_FUNCTIONS[0]
  const result = consolidate(sources.map((source) => source.grid), { function: fn.id, topRow: request.topRow, leftColumn: request.leftColumn })
  const width = result.grid[0]?.length ?? 0
  if (!result.grid.length || !width) fail('The source ranges are empty.')

  const matrix: CellMatrix = {}
  let height = result.grid.length
  const groups: Array<[number, number]> = []
  if (request.links) {
    const layout = linkedLayout(result)
    height = layout.length
    let firstDetail = -1
    layout.forEach((row, i) => {
      const line: Record<number, ICellData | null> = {}
      const sheetRow = origin.startRow + i
      if (row.kind === 'detail' && firstDetail < 0) firstDetail = i
      for (let c = 0; c < width; c++) {
        const column = origin.startColumn + c
        if (row.kind === 'detail') {
          const cells = row.cells[c]
          if (!cells.length) continue
          const refs = cells.map((cell) => absolute(sources[cell.source], cell))
          line[column] = formulaCell(refs.length === 1 ? `=${refs[0]}` : `=${fn.formula}(${refs.join(',')})`)
        } else if (row.kind === 'summary' && c >= result.labelColumns) {
          // Only columns that have something to add up get a formula; the rest stay empty like the plain result.
          if (firstDetail < 0 || result.grid[row.resultRow][c] === null) continue
          const name = columnName(column)
          line[column] = formulaCell(`=${fn.formula}(${name}${origin.startRow + firstDetail + 1}:${name}${sheetRow})`)
        } else {
          const cell = valueCell(row.values[c], { bold: row.kind === 'label' })
          if (cell) line[column] = cell
        }
      }
      if (row.kind === 'summary') {
        if (firstDetail >= 0) groups.push([origin.startRow + firstDetail, sheetRow - 1])
        firstDetail = -1
      }
      matrix[sheetRow] = line
    })
  } else {
    result.grid.forEach((values, r) => {
      const line: Record<number, ICellData | null> = {}
      values.forEach((value, c) => {
        const cell = valueCell(value, { bold: r < result.labelRows })
        if (cell) line[origin.startColumn + c] = cell
      })
      matrix[origin.startRow + r] = line
    })
  }

  const block: Rect = { startRow: origin.startRow, startColumn: origin.startColumn, endRow: origin.startRow + height - 1, endColumn: origin.startColumn + width - 1 }
  if (block.endRow >= target.sheet.getRowCount() || block.endColumn >= target.sheet.getColumnCount()) fail('The result does not fit on the sheet from that cell.')
  const overlapping = sources.find((source) => source.target.subUnitId === target.subUnitId
    && source.rect.startRow <= block.endRow && source.rect.endRow >= block.startRow
    && source.rect.startColumn <= block.endColumn && source.rect.endColumn >= block.startColumn)
  if (overlapping) fail('The result would overwrite one of the source ranges. Choose a destination away from them.')

  await transaction(context.engine, target.unitId, () => {
    setCells(context.engine, target, matrix)
    if (!groups.length) return
    // Detail rows become one outline level under their total, like Excel's linked consolidation.
    const outline = outlineOf(context, target)
    let levels = mapLevels(outline.rows.levels, block.startRow, block.endRow, () => 0)
    for (const [start, end] of groups) levels = mapLevels(levels, start, end, () => 1)
    const change = reconcile({ ...outline.rows, levels, summaryAfter: true }, (i) => isRawHidden(target.sheet, 'row', i))
    setHidden(context.engine, target, 'row', change.show, false)
    setHidden(context.engine, target, 'row', change.hide, true)
    context.state.set(target, 'outline', { ...outline, rows: change.axis })
  })
  select(context.engine, target, block)
  return { range: block, rows: height, columns: width }
}
