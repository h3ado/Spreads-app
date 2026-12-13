/**
 * What the tools need from the app's other features (charts, pivots, data tables,
 * formula auditing). The app passes an implementation built on those features'
 * controllers (src/ai/glue.ts); tests against the headless engine leave it out, and
 * the tools that depend on it then say the feature is not available.
 */
import type { QueryApi } from '../agent/query-tools'
import type { CellScalar } from './workbook'

export interface CellPosition {
  sheetId: string
  row: number
  column: number
}

export interface SheetRange {
  sheetId: string
  startRow: number
  endRow: number
  startColumn: number
  endColumn: number
}

export interface ChartInfo { sheetId: string; type: string; title: string; source: SheetRange }
export interface PivotInfo { sheetId: string; name: string; row: number; column: number }
export interface TableInfo { sheetId: string; name: string; range: SheetRange }
export interface DataTableInfo { name: string; rowCount: number; columns: Array<{ name: string; type: string }> }

export interface PivotRequest {
  source: SheetRange
  rows: string[]
  columns: string[]
  values: Array<{ column: string; aggregate: string }>
  destination: CellPosition | null
}

export interface Features {
  charts(): ChartInfo[]
  pivots(): PivotInfo[]
  tables(): TableInfo[]
  dataTables(): Promise<DataTableInfo[]>
  /** Relationships, measures and calculated columns of the data tables; null when there are none. */
  dataModel?(): Promise<unknown>
  query(sql: string, limit: number): Promise<{ columns: string[]; rows: CellScalar[][] }>
  related(cell: CellPosition, direction: 'precedents' | 'dependents', allLevels: boolean): Promise<SheetRange[]>
  evaluateSteps(ref: string): Promise<{ steps: string[]; text: string }>
  createChart(type: string, source: SheetRange, title: string | null): Promise<string>
  createPivot(request: PivotRequest): Promise<string>
  /** The workbook's queries (src/query), for the query tools; absent where the feature is not installed. */
  queries?(): QueryApi | null
}
