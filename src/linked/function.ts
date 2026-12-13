/**
 * FIELDVALUE(value, field_name): a field of a linked data type (Stocks,
 * Geography). It is also what the dot syntax calculates through: rewrite.ts
 * turns `=A2.Price` into `FIELDVALUE(A2,"Price")` for the engine only.
 *
 * Loaded on both threads like every custom function (no DOM imports). The UI
 * thread owns the entities (src/linked/store.ts) and posts a copy to the
 * formula worker whenever they change, then recalculates; this module keeps
 * that copy.
 *
 * Results, against Excel:
 *  - a cell that is not linked (or whose text no longer matches its entity): #VALUE!, as Excel;
 *  - a field the type does not have: Excel's #FIELD!, which Univer has no error
 *    value for, so #VALUE! here;
 *  - a field the type has but this entity has no data for: #N/A (Excel: #FIELD!);
 *  - a range (`=A2:A5.Price`): one value per cell, spilled.
 */
import type { BaseReferenceObject, BaseValueObject, FunctionVariantType } from '@univerjs/engine-formula'
import { BaseFunction } from '@univerjs/engine-formula'
import { cells, describe, error, ErrorType, FunctionType, fromPrimitive, grid, isError, scalar, toText } from '../functions/helpers'
import { cellKey, fieldValue, isLinkedValue, type LinkedState } from './model'

export const LINKED_CACHE_MESSAGE = 'spreadsheet-app.linked.entities'

/** Every open workbook's linked cells, by unit id. */
const cache = new Map<string, LinkedState>()

/** Replaces the copy of the entities (all open workbooks). */
export function setLinkedEntities(units: Record<string, LinkedState>): void {
  cache.clear()
  for (const [unitId, state] of Object.entries(units)) cache.set(unitId, state)
}

/** Worker side: take the entities the UI thread posts. */
export function installLinkedWorkerBridge(): void {
  const scope = globalThis as unknown as { addEventListener?: (type: 'message', listener: (event: MessageEvent) => void) => void; document?: unknown }
  if (scope.document) return
  scope.addEventListener?.('message', (event) => {
    const data = event.data as { type?: unknown; units?: Record<string, LinkedState> } | null
    if (data?.type === LINKED_CACHE_MESSAGE && data.units && typeof data.units === 'object') setLinkedEntities(data.units)
  })
}

/** Most cells one FIELDVALUE reads (a whole column is not a list of stocks). */
const MAX_CELLS = 100_000

function valueOf(unitId: string, sheetId: string, row: number, column: number, cellValue: BaseValueObject, field: string): BaseValueObject {
  if (cellValue.isError()) return cellValue
  const entity = cache.get(unitId)?.sheets[sheetId]?.[cellKey(row, column)]
  if (!isLinkedValue(entity, cellValue.isNull() ? null : cellValue.getValue())) return error(ErrorType.VALUE)
  const found = fieldValue(entity, field)
  // Excel: #FIELD!. Univer has no such error value.
  if (!found.ok) return error(ErrorType.VALUE)
  if (found.value === null || found.value === '') return error(ErrorType.NA)
  return fromPrimitive(found.value)
}

export class FieldValue extends BaseFunction {
  override minParams = 2
  override maxParams = 2
  override needsReferenceObject = true

  override calculate(value: FunctionVariantType, fieldName: FunctionVariantType): BaseValueObject {
    const name = toText(scalar(fieldName))
    if (isError(name)) return name
    if (!value.isReferenceObject()) {
      const plain = value as BaseValueObject
      return plain.isError() ? plain : error(ErrorType.VALUE)
    }
    const reference = value as BaseReferenceObject
    const range = reference.getRangeData()
    const unitId = reference.getUnitId()
    const sheetId = reference.getSheetId()
    const rows = range.endRow - range.startRow + 1
    const columns = range.endColumn - range.startColumn + 1
    if (!(rows > 0 && columns > 0) || rows * columns > MAX_CELLS) return error(ErrorType.VALUE)
    const values = cells(reference as unknown as FunctionVariantType)
    const out: BaseValueObject[][] = []
    for (let r = 0; r < rows; r++) {
      const row: BaseValueObject[] = []
      for (let c = 0; c < columns; c++) {
        row.push(valueOf(unitId, sheetId, range.startRow + r, range.startColumn + c, values[r]?.[c] ?? fromPrimitive(null), name))
      }
      out.push(row)
    }
    return grid(out)
  }
}

export const fieldValueDescription = describe('FIELDVALUE', FunctionType.Lookup, 'Returns a field of a linked data type (Stocks, Geography), as =A2.Price does', [
  ['value', 'A cell (or range) converted with Data > Stocks or Data > Geography', 'A2'],
  ['field_name', 'The field to return, such as "Price" or "Population"', '"Price"'],
])
