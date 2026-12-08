import type { FUniver, ICellData, Injector, IRange } from '@univerjs/presets'
import { FormulaDataModel } from '@univerjs/engine-formula'

/**
 * Where dynamic-array formulas spill, read from the live formula engine.
 *
 * A saved workbook holds only the formula cell and its own value: the range a
 * formula spills over and the values in it exist only in the engine. Anything
 * that needs them (Excel export, tests reading a spilled result) asks here.
 */
export interface SheetSpills {
  /** Spill range of each dynamic-array formula, by the formula cell's row then column. */
  ranges: Record<number, Record<number, IRange>>
  /** Calculated value of every cell inside a spill range (the formula cell included), at full precision. */
  cells: Record<number, Record<number, ICellData>>
}

/** Spills of one workbook, keyed by sheet id. Defaults to the active workbook. */
export function readSpills(univerAPI: FUniver, unitId = univerAPI.getActiveWorkbook()?.getId()): Record<string, SheetSpills> {
  const out: Record<string, SheetSpills> = {}
  if (!unitId) return out
  const model = (univerAPI as unknown as { _injector: Injector })._injector.get(FormulaDataModel)
  const ranges = model.getArrayFormulaRange()[unitId] ?? {}
  const cells = model.getArrayFormulaCellData()[unitId] ?? {}
  for (const sheetId of new Set([...Object.keys(ranges), ...Object.keys(cells)])) {
    out[sheetId] = {
      ranges: (ranges[sheetId] ?? {}) as SheetSpills['ranges'],
      cells: (cells[sheetId] ?? {}) as SheetSpills['cells'],
    }
  }
  return out
}
