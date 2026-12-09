/**
 * Runs a ToolPak tool against the workbook: reads the input ranges, runs the
 * pure tool, and writes its grid as static values (as Excel does) into an
 * output range or a new sheet, each as one undoable step. Charts are drawn
 * afterwards by the controller, which has the charts feature at hand.
 */
import type { FUniver } from '@univerjs/presets'
import { cellName, type RangeRef } from '../../whatif/refs'
import { AnalysisError, WorkbookAccess } from '../workbook'
import type { Grid } from './grid'
import { ToolError } from './grid'
import { RANGE_OPTIONS, runTool, type ToolId, type ToolOptions, toolLabel } from './tools'

export type OutputTarget = { kind: 'range'; ref: string } | { kind: 'sheet'; name?: string }

/** Tool options with every range given as reference text (`$A$1:$B$20`, `Sheet2!A1:A9`). */
export type ToolRequest<K extends ToolId = ToolId> = {
  tool: K
  options: { [P in keyof ToolOptions[K]]?: ToolOptions[K][P] | string | null }
  output?: OutputTarget
  /** Write over cells that already hold something. Without it, such a run is refused with `OverwriteError`. */
  overwrite?: boolean
}

export interface ToolRun {
  unitId: string
  sheetId: string
  /** Where the output landed. */
  range: RangeRef
  grid: Grid
}

/** The output range holds data: Excel asks before writing over it. */
export class OverwriteError extends AnalysisError {}

export class ToolPakService {
  readonly access: WorkbookAccess

  constructor(api: FUniver) {
    this.access = new WorkbookAccess(api)
  }

  private async settled(): Promise<void> {
    try {
      await this.access.api.getFormula().onCalculationResultApplied(60_000)
    } catch {
      // Use the values there are.
    }
  }

  /** Reads the ranges a request names and runs the tool, without writing anything. */
  async compute(request: ToolRequest, unitId = this.access.activeUnitId()): Promise<Grid> {
    await this.settled()
    const sheetId = this.access.activeSheetId(unitId)
    const options: Record<string, unknown> = { ...request.options }
    for (const key of RANGE_OPTIONS[request.tool] ?? []) {
      const value = options[key]
      if (typeof value === 'string' && value.trim()) {
        const label = key === 'bins' ? 'Bin Range' : key.startsWith('input') ? 'Input Range' : key
        options[key] = this.access.read(unitId, this.access.range(value, unitId, sheetId, label))
      } else if (key === 'bins') options[key] = null
      else if (!Array.isArray(value)) throw new AnalysisError('Input range must be a contiguous reference.')
    }
    try {
      return runTool(request.tool, options as never)
    } catch (error) {
      if (error instanceof ToolError) throw new AnalysisError(error.message)
      throw error
    }
  }

  async run(request: ToolRequest, unitId = this.access.activeUnitId()): Promise<ToolRun> {
    const grid = await this.compute(request, unitId)
    const output = request.output ?? { kind: 'sheet' }
    if (output.kind === 'range') {
      const sheetId = this.access.activeSheetId(unitId)
      const at = this.access.range(output.ref, unitId, sheetId, 'Output Range')
      const range: RangeRef = {
        sheetId: at.sheetId, startRow: at.startRow, startColumn: at.startColumn,
        endRow: at.startRow + Math.max(grid.rows, 1) - 1, endColumn: at.startColumn + Math.max(grid.columns, 1) - 1,
      }
      const sheet = this.access.sheet(unitId, at.sheetId)
      if (range.endRow >= sheet.getRowCount() || range.endColumn >= sheet.getColumnCount()) throw new AnalysisError('The output does not fit on the sheet from that cell.')
      if (!request.overwrite && this.access.occupied(unitId, range)) {
        throw new OverwriteError(`Output range will overwrite existing data. Press OK to overwrite data in range: ${cellName({ row: range.startRow, column: range.startColumn }, true)}`)
      }
      this.access.writeGrid(unitId, at.sheetId, { row: at.startRow, column: at.startColumn }, grid)
      return { unitId, sheetId: at.sheetId, range, grid }
    }
    const name = output.name?.trim() || toolLabel(request.tool).replace(/[:\\/?*[\]]/g, '').slice(0, 31)
    if (output.name && /[:\\/?*[\]]/.test(output.name)) throw new AnalysisError('A sheet name cannot contain : \\ / ? * [ or ].')
    const sheetId = this.access.insertSheet(unitId, name, grid)
    return { unitId, sheetId, range: { sheetId, startRow: 0, startColumn: 0, endRow: Math.max(grid.rows, 1) - 1, endColumn: Math.max(grid.columns, 1) - 1 }, grid }
  }
}
