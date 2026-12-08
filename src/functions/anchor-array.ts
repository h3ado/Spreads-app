import type { BaseReferenceObject, BaseValueObject, FormulaDataModel, FunctionVariantType } from '@univerjs/engine-formula'
import type { IRange } from '@univerjs/presets'
import { BaseFunction } from '@univerjs/engine-formula'
import { describe, error, ErrorType, FunctionType } from './helpers'

/** Where the engine keeps the spill ranges it has worked out during the calculation that is running. */
export interface SpillRanges {
  getUnitArrayFormula(): Record<string, Record<string, Record<number, Record<number, IRange | null | undefined> | undefined> | undefined> | undefined>
}

type Ranges = ReturnType<SpillRanges['getUnitArrayFormula']>

/**
 * ANCHORARRAY(cell): everything the formula in `cell` spills, as a reference.
 * It is what Excel's spill operator means (`A1#`) and how Excel stores that
 * operator in a file. Formulas reach it through the rewrite in rewrite.ts;
 * Univer's own `#` is an unfinished stub that always answers #VALUE!.
 *
 * It is an "address function", like OFFSET: the engine evaluates it while
 * working out dependencies, so a formula using it is recalculated when cells
 * of the spill change, and it also depends on the anchor cell through its
 * argument, so it is recalculated after the spilling formula whenever that
 * formula's result (and with it the size of the spill) changes.
 */
export class AnchorArray extends BaseFunction {
  override minParams = 1
  override maxParams = 1
  override needsReferenceObject = true
  override needsFormulaDataModel = true

  private model: FormulaDataModel | null = null
  private runtime: SpillRanges | null = null

  override isAddress(): boolean {
    return true
  }

  override setFormulaDataModel(model: FormulaDataModel): void {
    this.model = model
  }

  /** Given the engine's runtime service once per engine (rewrite-install.ts); without it only the last finished calculation is known. */
  attach(runtime: SpillRanges): void {
    this.runtime = runtime
  }

  override calculate(anchor: BaseValueObject): BaseValueObject {
    const source = anchor as FunctionVariantType
    if (!source.isReferenceObject()) return (source as BaseValueObject).isError() ? source as BaseValueObject : error(ErrorType.VALUE)
    const reference = source as BaseReferenceObject
    const { startRow: row, startColumn: column } = reference.getRangePosition()
    const unitId = reference.getUnitId()
    const sheetId = reference.getSheetId()
    const at = (ranges: Ranges | undefined) => ranges?.[unitId]?.[sheetId]?.[row]?.[column]
    // The calculation in progress knows the new size of a spill before it is stored anywhere else.
    const spill = at(this.runtime?.getUnitArrayFormula()) ?? at(this.model?.getArrayFormulaRange() as Ranges | undefined)
    if (spill) return this.createReferenceObject(reference, { ...spill }) as unknown as BaseValueObject
    // A formula that returns a single value "spills" into its own cell; a constant has no spill at all.
    const formula = this.model?.getFormulaStringByCell(row, column, sheetId, unitId)
    if (!formula) return error(ErrorType.REF)
    return this.createReferenceObject(reference, { startRow: row, endRow: row, startColumn: column, endColumn: column }) as unknown as BaseValueObject
  }
}

export const anchorArrayDescription = describe(
  'ANCHORARRAY',
  FunctionType.Lookup,
  'Returns the whole range a dynamic-array formula spills into. Usually written with the spill operator: A1#.',
  [['cell', 'The cell that holds the dynamic-array formula.', 'A1']],
)
