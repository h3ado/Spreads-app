import type { Injector, IWorkbookData } from '@univerjs/presets'
import { IUniverInstanceService } from '@univerjs/presets'
import { type AuditEngine, createAuditEngine } from '../../src/audit/engine'
import type { GraphCell, GraphRange, TraceResult } from '../../src/audit/graph'
import { columnName, parseCell, parseRange } from '../../src/io/a1'
import { type CellValue, createHeadlessEngine, type HeadlessEngine } from '../parity/engine'

export const UNIT = 'audit'

export function twoSheets(): Partial<IWorkbookData> {
  return {
    id: UNIT,
    sheetOrder: ['s1', 's2'],
    sheets: {
      s1: { id: 's1', name: 'Sheet1', rowCount: 200, columnCount: 30 },
      s2: { id: 's2', name: 'My Data', rowCount: 100, columnCount: 20 },
    },
  }
}

export interface Rig {
  engine: HeadlessEngine
  injector: Injector
  audit: AuditEngine
  /** Writes cells on any sheet (default the first) and waits for the recalculation. */
  set(cells: Record<string, CellValue>, sheetId?: string): Promise<void>
  /** Direct (or `levels`) precedents of a cell as sorted text: `A1`, `A1:B2`, `My Data!C3`; dynamic ones end in `~`, spill owners in `#`. */
  precedents(address: string, levels?: number, sheetId?: string): Promise<string[]>
  dependents(address: string, levels?: number, sheetId?: string): Promise<string[]>
  trace(address: string, direction: 'precedents' | 'dependents', levels?: number, sheetId?: string): Promise<TraceResult>
  dispose(): void
}

export function at(address: string, sheetId = 's1'): GraphCell {
  const cell = parseCell(address)
  if (!cell) throw new Error(`Not a cell: ${address}`)
  return { sheetId, ...cell }
}

export function area(text: string, sheetId = 's1'): GraphRange {
  const range = parseRange(text)
  if (!range) throw new Error(`Not a range: ${text}`)
  return { sheetId, ...range }
}

const SHEET_NAMES: Record<string, string> = { s1: '', s2: 'My Data!' }

export function rangeText(range: GraphRange): string {
  const a = `${columnName(range.startColumn)}${range.startRow + 1}`
  const b = `${columnName(range.endColumn)}${range.endRow + 1}`
  return `${SHEET_NAMES[range.sheetId] ?? `${range.sheetId}!`}${a === b ? a : `${a}:${b}`}`
}

export const cellText = (cell: GraphCell): string => rangeText({ sheetId: cell.sheetId, startRow: cell.row, endRow: cell.row, startColumn: cell.column, endColumn: cell.column })

/** The real engine, headless, with the audit engine on the same thread. */
export function createRig(workbook: Partial<IWorkbookData> = twoSheets()): Rig {
  const engine = createHeadlessEngine({ workbook })
  const injector = (engine.univerAPI as unknown as { _injector: Injector })._injector
  const unitId = engine.univerAPI.getActiveWorkbook()!.getId()
  injector.get(IUniverInstanceService).focusUnit(unitId)
  const audit = createAuditEngine(injector)
  const sheetOf = (sheetId: string) => engine.univerAPI.getActiveWorkbook()!.getSheetBySheetId(sheetId)!
  const trace: Rig['trace'] = (address, direction, levels = 1, sheetId = 's1') => audit.trace({ unitId, cells: [at(address, sheetId)], direction, levels })
  return {
    engine,
    injector,
    audit,
    async set(cells, sheetId = 's1') {
      for (const [address, value] of Object.entries(cells)) sheetOf(sheetId).getRange(address).setValue(value ?? '')
      await engine.set({})
    },
    trace,
    async precedents(address, levels = 1, sheetId = 's1') {
      const { edges } = await trace(address, 'precedents', levels, sheetId)
      return [...new Set(edges.map(({ from }) => rangeText(from) + (from.kind === 'dynamic' ? '~' : from.kind === 'spill' ? '#' : '')))].sort()
    },
    async dependents(address, levels = 1, sheetId = 's1') {
      const { edges } = await trace(address, 'dependents', levels, sheetId)
      return [...new Set(edges.map(({ to }) => cellText(to)))].sort()
    },
    dispose() {
      engine.dispose()
    },
  }
}
