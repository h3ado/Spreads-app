import type { BaseReferenceObject, BaseValueObject, FunctionVariantType } from '@univerjs/engine-formula'
import { BaseFunction } from '@univerjs/engine-formula'
import { cells, describe, error, ErrorType, FunctionType, grid, isError, optionalNumber } from './helpers'

/**
 * TRIMRANGE(range, [trim_rows], [trim_cols]): the range without the blank rows
 * and columns at its edges. Trim modes: 0 none, 1 leading, 2 trailing, 3 both (default).
 *
 * Only truly empty cells count as blank; a formula that returns "" does not.
 * A range that is blank throughout has nothing left to refer to and gives #REF!.
 */
export class TrimRange extends BaseFunction {
  override minParams = 1
  override maxParams = 3
  override needsReferenceObject = true

  override calculate(range: BaseValueObject, trimRows?: BaseValueObject, trimColumns?: BaseValueObject): BaseValueObject {
    const source = range as FunctionVariantType
    if (!source.isReferenceObject() && (source as BaseValueObject).isError()) return source as BaseValueObject
    const rowMode = optionalNumber(trimRows, 3)
    if (isError(rowMode)) return rowMode
    const columnMode = optionalNumber(trimColumns, 3)
    if (isError(columnMode)) return columnMode
    if (![0, 1, 2, 3].includes(rowMode) || ![0, 1, 2, 3].includes(columnMode)) return error(ErrorType.VALUE)

    const values = cells(source)
    const rowUsed = values.map((row) => row.some((cell) => !cell.isNull()))
    const columnUsed = values[0].map((_, c) => values.some((row) => !row[c].isNull()))
    if (!rowUsed.includes(true)) return error(ErrorType.REF)

    const top = rowMode & 1 ? rowUsed.indexOf(true) : 0
    const bottom = rowMode & 2 ? rowUsed.lastIndexOf(true) : values.length - 1
    const left = columnMode & 1 ? columnUsed.indexOf(true) : 0
    const right = columnMode & 2 ? columnUsed.lastIndexOf(true) : values[0].length - 1

    if (source.isReferenceObject()) {
      // Hand back a reference, as Excel does, so the result still works where a range is required.
      const reference = source as BaseReferenceObject
      const { startRow, startColumn } = reference.getRangeData()
      const trimmed = this.createReferenceObject(reference, {
        startRow: startRow + top,
        endRow: startRow + bottom,
        startColumn: startColumn + left,
        endColumn: startColumn + right,
      })
      return trimmed as unknown as BaseValueObject
    }
    return grid(values.slice(top, bottom + 1).map((row) => row.slice(left, right + 1)))
  }
}

export const trimRangeDescription = describe(
  'TRIMRANGE',
  FunctionType.Lookup,
  'Excludes blank rows and columns from the outer edges of a range or array.',
  [
    ['range', 'The range or array to trim.', 'A:C'],
    ['trim_rows', '0 none, 1 leading blank rows, 2 trailing blank rows, 3 both (default).', '3', 'optional'],
    ['trim_cols', '0 none, 1 leading blank columns, 2 trailing blank columns, 3 both (default).', '3', 'optional'],
  ],
)
