import type { BaseValueObject } from '@univerjs/engine-formula'
import { ArrayValueObject, BooleanValueObject, ErrorType, ErrorValueObject, NullValueObject, NumberValueObject, StringValueObject } from '@univerjs/engine-formula'

/** Shorthand for building arguments and reading results when a function class is called directly. */

export type Plain = string | number | boolean | null

export const num = (value: number) => NumberValueObject.create(value)
export const str = (value: string) => StringValueObject.create(value)
export const bool = (value: boolean) => BooleanValueObject.create(value)
export const empty = () => NullValueObject.create()
export const err = (type: ErrorType) => ErrorValueObject.create(type)

export function value(plain: Plain | BaseValueObject): BaseValueObject {
  if (plain === null) return empty()
  if (typeof plain === 'number') return num(plain)
  if (typeof plain === 'string') return str(plain)
  if (typeof plain === 'boolean') return bool(plain)
  return plain
}

/** An array argument, like a range or an array constant. */
export function array(rows: Array<Array<Plain | BaseValueObject>>): ArrayValueObject {
  return ArrayValueObject.create({
    calculateValueList: rows.map((row) => row.map(value)),
    rowCount: rows.length,
    columnCount: rows[0].length,
    unitId: '',
    sheetId: '',
    row: -1,
    column: -1,
  })
}

export const column = (values: Array<Plain | BaseValueObject>) => array(values.map((v) => [v]))

/** A result as plain JavaScript: a scalar, or rows of scalars for an array. Empty cells are null. */
export function plain(result: unknown): Plain | Plain[][] {
  const object = result as BaseValueObject
  if (object.isArray()) {
    const arr = object as ArrayValueObject
    const rows: Plain[][] = []
    for (let r = 0; r < arr.getRowCount(); r++) {
      const row: Plain[] = []
      for (let c = 0; c < arr.getColumnCount(); c++) row.push(plain(arr.get(r, c) ?? empty()) as Plain)
      rows.push(row)
    }
    return rows
  }
  return object.isNull() ? null : object.getValue()
}

export { ErrorType }
