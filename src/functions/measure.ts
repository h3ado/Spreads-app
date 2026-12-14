import type { FunctionVariantType } from '@univerjs/engine-formula'
import { AsyncObject, BaseFunction } from '@univerjs/engine-formula'
import { blank, cells, describe, error, ErrorType, FunctionType, grid, type Primitive, scalar, toText } from './helpers'
import { ERRORS, type MeasureRequest, primitive, sendToHost, type SqlFunctionRequest } from './sql'

/**
 * Data-model measures in cells (src/data/model/dax):
 *
 *   =MEASURE("Total Sales")
 *   =MEASURE("Total Sales", "Region[Name]", "West", "'Date'[Year]", 2024)
 *   =CUBEVALUE("ThisWorkbookDataModel", "[Measures].[Total Sales]", "[Region].[Name].&[West]")
 *
 * Both evaluate one measure in a filter context made of column = value filters (a
 * range of values means any of them). CUBEVALUE is a lite version of Excel's: the
 * only connection is ThisWorkbookDataModel, and its members are one
 * `[Measures].[Name]` plus any number of `[Table].[Column].&[Value]`; no sets,
 * no CUBEMEMBER cells. The measure is computed on the UI thread, which owns the
 * database, over the same private channel as =SQL() (src/functions/sql.ts). A blank
 * result is an empty cell; an unknown measure is #N/A, other problems #VALUE!
 * (the reason is shown as a message).
 */

const CONNECTION = 'thisworkbookdatamodel'

/** `Region[Name]` or `'Sales Data'[Amount]` as typed in a MEASURE() argument. */
export function parseColumnText(text: string): { table: string; column: string } | null {
  const match = /^\s*(?:'((?:[^']|'')+)'|([^'[\]]+?))\s*\[((?:[^\]]|\]\])+)\]\s*$/.exec(text)
  if (!match) return null
  const table = match[1] !== undefined ? match[1].replace(/''/g, "'") : match[2].trim()
  return { table, column: match[3].replace(/]]/g, ']') }
}

export type CubeMember =
  | { kind: 'measure'; name: string }
  | { kind: 'member'; table: string; column: string; value: string }

/** `[Measures].[Total Sales]` or `[Region].[Name].&[West]` (also `[Region].[Name].[West]`). */
export function parseCubeMember(text: string): CubeMember | null {
  const parts: string[] = []
  let i = 0
  const source = text.trim()
  while (i < source.length) {
    if (parts.length) {
      if (source.startsWith('.&', i)) i += 2
      else if (source[i] === '.') i += 1
      else return null
    }
    if (source[i] !== '[') return null
    let value = ''
    i++
    for (;;) {
      if (i >= source.length) return null
      if (source[i] === ']') {
        if (source[i + 1] === ']') {
          value += ']'
          i += 2
          continue
        }
        i++
        break
      }
      value += source[i++]
    }
    parts.push(value)
  }
  if (parts.length === 2 && parts[0].toLowerCase() === 'measures') return { kind: 'measure', name: parts[1] }
  if (parts.length === 3 && parts[0] && parts[1]) return { kind: 'member', table: parts[0], column: parts[1], value: parts[2] }
  return null
}

function evaluate(request: Omit<SqlFunctionRequest, 'measure'>, measure: MeasureRequest): AsyncObject {
  const result = sendToHost({ ...request, measure }).then(
    (response) => {
      if (!response.ok) return error(ERRORS[response.error])
      const value = response.rows[0]?.[0] ?? null
      return value === null ? blank() : grid([[value]])
    },
    () => error(ErrorType.VALUE),
  )
  return new AsyncObject(result)
}

export class Measure extends BaseFunction {
  override minParams = 1
  override maxParams = 255

  override isAsync(): boolean {
    return true
  }

  override calculate(name: FunctionVariantType, ...rest: FunctionVariantType[]): AsyncObject | ReturnType<typeof error> {
    const measureName = toText(scalar(name))
    if (typeof measureName !== 'string') return measureName
    if (rest.length % 2 === 1) return error(ErrorType.VALUE)
    const filters: MeasureRequest['filters'] = []
    for (let i = 0; i < rest.length; i += 2) {
      const columnText = toText(scalar(rest[i]))
      if (typeof columnText !== 'string') return columnText
      const column = parseColumnText(columnText)
      if (!column) return error(ErrorType.VALUE)
      const values: Primitive[] = cells(rest[i + 1]).flat().map(primitive)
      filters.push({ ...column, values })
    }
    return evaluate(this.request(), { fn: 'MEASURE', name: measureName, filters })
  }

  private request(): Omit<SqlFunctionRequest, 'measure'> {
    return { unitId: this.unitId ?? '', sheetId: this.subUnitId ?? '', row: this.row, column: this.column, query: '', args: [] }
  }
}

export class CubeValue extends BaseFunction {
  override minParams = 2
  override maxParams = 255

  override isAsync(): boolean {
    return true
  }

  override calculate(connection: FunctionVariantType, ...members: FunctionVariantType[]): AsyncObject | ReturnType<typeof error> {
    const name = toText(scalar(connection))
    if (typeof name !== 'string') return name
    if (name.trim().toLowerCase() !== CONNECTION) return error(ErrorType.NAME)
    let measure: string | null = null
    const filters = new Map<string, MeasureRequest['filters'][number]>()
    for (const arg of members) {
      for (const cell of cells(arg).flat()) {
        if (cell.isNull()) continue
        const text = toText(cell)
        if (typeof text !== 'string') return text
        const member = parseCubeMember(text)
        if (!member) return error(ErrorType.VALUE)
        if (member.kind === 'measure') {
          if (measure !== null) return error(ErrorType.VALUE)
          measure = member.name
          continue
        }
        // Several members of one column are any of them.
        const key = `${member.table.toLowerCase()}\u0000${member.column.toLowerCase()}`
        const filter = filters.get(key) ?? { table: member.table, column: member.column, values: [] }
        filter.values.push(member.value)
        filters.set(key, filter)
      }
    }
    if (measure === null) return error(ErrorType.NA)
    return evaluate({ unitId: this.unitId ?? '', sheetId: this.subUnitId ?? '', row: this.row, column: this.column, query: '', args: [] }, { fn: 'CUBEVALUE', name: measure, filters: [...filters.values()] })
  }
}

export const measureDescriptions = [
  describe(
    'MEASURE',
    FunctionType.Web,
    'Returns the value of a data-model measure, optionally filtered by columns.',
    [
      ['measure_name', 'The name of a measure in Data › Relationships › Measures.', '"Total Sales"'],
      ['column', 'A column to filter, written Table[Column].', '"Region[Name]"', 'optional repeat'],
      ['value', 'The value (or a range of values) the column must have.', '"West"', 'optional repeat'],
    ],
    'Evaluates a DAX measure of the workbook\'s data model over every row, or only where each named column has the given value. A blank result is an empty cell; #N/A means there is no such measure.',
  ),
  describe(
    'CUBEVALUE',
    FunctionType.Web,
    'Returns a measure of the workbook\'s data model for a set of members.',
    [
      ['connection', 'Always "ThisWorkbookDataModel".', '"ThisWorkbookDataModel"'],
      ['member_expression', 'One "[Measures].[Name]" and any number of "[Table].[Column].&[Value]" members.', '"[Measures].[Total Sales]"', 'optional repeat'],
    ],
    'A lite CUBEVALUE for the workbook\'s own data model: one measure and simple member filters on columns (several members of one column mean any of them). Other connections give #NAME?.',
  ),
]
