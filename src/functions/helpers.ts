import type { BaseValueObject, FunctionVariantType, IFunctionInfo } from '@univerjs/engine-formula'
import {
  ArrayValueObject,
  BooleanValueObject,
  ErrorType,
  ErrorValueObject,
  FunctionType,
  NullValueObject,
  NumberValueObject,
  StringValueObject,
} from '@univerjs/engine-formula'

/**
 * Small building blocks shared by the functions in this folder: making result
 * values, reading arguments the way Excel coerces them, and describing a
 * function for autocomplete.
 */

// ---------------------------------------------------------------------------
// Results
// ---------------------------------------------------------------------------

export const error = (type: ErrorType): ErrorValueObject => ErrorValueObject.create(type)
export const text = (value: string): BaseValueObject => StringValueObject.create(value)
export const logical = (value: boolean): BaseValueObject => BooleanValueObject.create(value)
export const blank = (): BaseValueObject => NullValueObject.create()

/** A number result. Infinity and NaN have no cell representation, so they become #NUM! as in Excel. */
export function number(value: number): BaseValueObject {
  return Number.isFinite(value) ? NumberValueObject.create(value) : error(ErrorType.NUM)
}

export type Primitive = string | number | boolean | null

export function fromPrimitive(value: Primitive | BaseValueObject): BaseValueObject {
  if (value === null) return blank()
  if (typeof value === 'number') return number(value)
  if (typeof value === 'string') return text(value)
  if (typeof value === 'boolean') return logical(value)
  return value
}

/** An array result. A 1x1 grid collapses to its only value, like every Excel array function. */
export function grid(rows: Array<Array<Primitive | BaseValueObject>>): BaseValueObject {
  const cells = rows.map((row) => row.map(fromPrimitive))
  if (cells.length === 0 || cells[0].length === 0) return error(ErrorType.CALC)
  if (cells.length === 1 && cells[0].length === 1) return cells[0][0]
  return ArrayValueObject.create({
    calculateValueList: cells,
    rowCount: cells.length,
    columnCount: cells[0].length,
    unitId: '',
    sheetId: '',
    row: -1,
    column: -1,
  })
}

// ---------------------------------------------------------------------------
// Arguments
// ---------------------------------------------------------------------------

/** Turns a cell or range reference into the values it points at; value arguments pass through. */
export function resolve(arg: FunctionVariantType): BaseValueObject {
  if (!arg.isReferenceObject()) return arg as BaseValueObject
  const reference = arg as Exclude<FunctionVariantType, BaseValueObject>
  return reference.toArrayValueObject()
}

/** The argument as a rectangle of cells. Scalars become 1x1; empty cells are null values. */
export function cells(arg: FunctionVariantType): BaseValueObject[][] {
  const value = resolve(arg)
  if (!value.isArray()) return [[value]]
  const array = value as ArrayValueObject
  const rows: BaseValueObject[][] = []
  for (let r = 0; r < array.getRowCount(); r++) {
    const row: BaseValueObject[] = []
    for (let c = 0; c < array.getColumnCount(); c++) row.push(array.get(r, c) ?? blank())
    rows.push(row)
  }
  return rows
}

/** The argument as one value: the top-left cell when a range or array is given. */
export function scalar(arg: FunctionVariantType | undefined): BaseValueObject {
  if (arg === undefined) return blank()
  const value = resolve(arg)
  if (!value.isArray()) return value
  return (value as ArrayValueObject).get(0, 0) ?? blank()
}

/** True when an optional argument was left out or passed empty (`F(a,,c)`). */
export function omitted(arg: FunctionVariantType | undefined): boolean {
  return arg === undefined || (!arg.isReferenceObject() && (arg as BaseValueObject).isNull())
}

/** Type guard for the "value or error" results the readers below return. */
export function isError(value: unknown): value is ErrorValueObject {
  return value instanceof ErrorValueObject
}

/**
 * A scalar as a number, the way Excel coerces a directly typed argument:
 * TRUE/FALSE are 1/0, numeric text is its number, empty is 0, other text is #VALUE!.
 */
export function toNumber(value: BaseValueObject): number | ErrorValueObject {
  if (value.isError()) return value as ErrorValueObject
  if (value.isNull()) return 0
  if (value.isNumber()) return value.getValue() as number
  if (value.isBoolean()) return value.getValue() ? 1 : 0
  if (value.isString()) {
    const raw = String(value.getValue()).trim()
    if (raw !== '') {
      const percent = raw.endsWith('%')
      const parsed = Number(percent ? raw.slice(0, -1) : raw.replace(/,(?=\d{3})/g, ''))
      if (!Number.isNaN(parsed)) return percent ? parsed / 100 : parsed
    }
  }
  return error(ErrorType.VALUE)
}

/** A scalar as text: numbers print in General format, booleans as TRUE/FALSE, empty as "". */
export function toText(value: BaseValueObject): string | ErrorValueObject {
  if (value.isError()) return value as ErrorValueObject
  if (value.isNull()) return ''
  if (value.isBoolean()) return value.getValue() ? 'TRUE' : 'FALSE'
  return String(value.getValue())
}

/** A scalar as a logical: numbers are true unless zero, "TRUE"/"FALSE" text counts, other text is #VALUE!. */
export function toBoolean(value: BaseValueObject): boolean | ErrorValueObject {
  if (value.isError()) return value as ErrorValueObject
  if (value.isNull()) return false
  if (value.isBoolean()) return Boolean(value.getValue())
  if (value.isNumber()) return value.getValue() !== 0
  const raw = String(value.getValue()).trim().toUpperCase()
  if (raw === 'TRUE') return true
  if (raw === 'FALSE') return false
  return error(ErrorType.VALUE)
}

/** Optional numeric argument with a default. */
export function optionalNumber(arg: FunctionVariantType | undefined, fallback: number): number | ErrorValueObject {
  return omitted(arg) ? fallback : toNumber(scalar(arg))
}

/**
 * Applies a scalar function to every combination of array arguments, with Excel's
 * broadcasting: a 1x1 argument repeats, a single row or column stretches, and a
 * position outside an argument's extent is #N/A.
 */
export function broadcast(args: FunctionVariantType[], fn: (...values: BaseValueObject[]) => BaseValueObject): BaseValueObject {
  const grids = args.map(cells)
  const rowCount = Math.max(...grids.map((g) => g.length))
  const columnCount = Math.max(...grids.map((g) => g[0].length))
  const na = error(ErrorType.NA)
  const pick = (g: BaseValueObject[][], r: number, c: number) => {
    const row = g.length === 1 ? g[0] : g[r]
    if (!row) return na
    return (row.length === 1 ? row[0] : row[c]) ?? na
  }
  const rows: BaseValueObject[][] = []
  for (let r = 0; r < rowCount; r++) {
    const row: BaseValueObject[] = []
    for (let c = 0; c < columnCount; c++) row.push(fn(...grids.map((g) => pick(g, r, c))))
    rows.push(row)
  }
  return grid(rows)
}

// ---------------------------------------------------------------------------
// Autocomplete help
// ---------------------------------------------------------------------------

export { ErrorType, FunctionType }

type ParameterSpec = [name: string, detail: string, example: string, flags?: 'optional' | 'repeat' | 'optional repeat']

/** Builds the help entry shown in formula autocomplete and the function picker. */
export function describe(name: string, type: FunctionType, summary: string, parameters: ParameterSpec[], details = summary): IFunctionInfo {
  return {
    functionName: name,
    functionType: type,
    abstract: summary,
    description: details,
    functionParameter: parameters.map(([parameterName, detail, example, flags = '']) => ({
      name: parameterName,
      detail,
      example,
      require: flags.includes('optional') ? 0 : 1,
      repeat: flags.includes('repeat') ? 1 : 0,
    })),
  }
}
