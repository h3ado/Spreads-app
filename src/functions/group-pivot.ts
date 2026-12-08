import type { BaseValueObject, FunctionVariantType, LambdaValueObjectObject } from '@univerjs/engine-formula'
import { BaseFunction } from '@univerjs/engine-formula'
import { blank, cells, describe, error, ErrorType, FunctionType, grid, isError, number, scalar, text, toBoolean, toNumber } from './helpers'

/**
 * GROUPBY and PIVOTBY: aggregate a table by row keys (and column keys).
 *
 * Univer ships a GROUPBY that knows seven aggregate names, ignores `field_headers`
 * and cannot sort by a value column, and it has no PIVOTBY. Both are implemented
 * here on one grouping core, so GROUPBY is registered over Univer's.
 *
 * The aggregate is given the way Excel takes it: a bare function name (SUM, AVERAGE,
 * MEDIAN, ...), a LAMBDA of the group's values (optionally also the total's values,
 * like PERCENTOF), or for GROUPBY several of them in HSTACK. A bare name is not a
 * value, so these functions read their arguments as syntax nodes (`needsAstChildren`).
 *
 * Not verified against Excel, because no Excel was available: the exact text of
 * generated headers ("Row Field 1", "Value 1") and where shown field headers sit in
 * PIVOTBY. Subtotals (total depth 2) are implemented for GROUPBY only; PIVOTBY gives
 * grand totals at that depth.
 */

type AstNode = Parameters<BaseFunction['calculateAst']>[0][number]
type GetVariant = Parameters<BaseFunction['calculateAst']>[1]

// ---------------------------------------------------------------------------
// Aggregates
// ---------------------------------------------------------------------------

interface Aggregator {
  label: string
  apply: (subset: BaseValueObject[], total: BaseValueObject[]) => BaseValueObject
}

/** Numbers in the cells, the way SUM reads a range: text, logicals and blanks are skipped, errors win. */
function numeric(values: BaseValueObject[]): number[] | BaseValueObject {
  const out: number[] = []
  for (const value of values) {
    if (value.isError()) return value
    if (value.isNumber()) out.push(value.getValue() as number)
  }
  return out
}

function overNumbers(fn: (n: number[]) => BaseValueObject): Aggregator['apply'] {
  return (subset) => {
    const n = numeric(subset)
    return Array.isArray(n) ? fn(n) : n
  }
}

const sum = (n: number[]) => n.reduce((a, b) => a + b, 0)

function variance(n: number[], sample: boolean): number | null {
  const divisor = n.length - (sample ? 1 : 0)
  if (divisor <= 0) return null
  const mean = sum(n) / n.length
  return n.reduce((acc, x) => acc + (x - mean) ** 2, 0) / divisor
}

const spread = (sample: boolean, root: boolean) => overNumbers((n) => {
  const v = variance(n, sample)
  return v === null ? error(ErrorType.DIV_BY_ZERO) : number(root ? Math.sqrt(v) : v)
})

function displayText(value: BaseValueObject): string {
  if (value.isNull()) return ''
  if (value.isBoolean()) return value.getValue() ? 'TRUE' : 'FALSE'
  return String(value.getValue())
}

const NAMED: Record<string, Aggregator['apply']> = {
  SUM: overNumbers((n) => number(sum(n))),
  AVERAGE: overNumbers((n) => (n.length ? number(sum(n) / n.length) : error(ErrorType.DIV_BY_ZERO))),
  COUNT: overNumbers((n) => number(n.length)),
  COUNTA: (subset) => number(subset.filter((value) => !value.isNull()).length),
  MAX: overNumbers((n) => number(n.length ? Math.max(...n) : 0)),
  MIN: overNumbers((n) => number(n.length ? Math.min(...n) : 0)),
  PRODUCT: overNumbers((n) => number(n.length ? n.reduce((a, b) => a * b, 1) : 0)),
  MEDIAN: overNumbers((n) => {
    if (!n.length) return error(ErrorType.NUM)
    const sorted = [...n].sort((a, b) => a - b)
    const mid = sorted.length >> 1
    return number(sorted.length % 2 ? sorted[mid] : (sorted[mid - 1] + sorted[mid]) / 2)
  }),
  'MODE.SNGL': overNumbers((n) => {
    const counts = new Map<number, number>()
    let best: number | null = null
    for (const x of n) {
      const count = (counts.get(x) ?? 0) + 1
      counts.set(x, count)
      // Ties go to the value that reached the count first, which is the one appearing first.
      if (count > 1 && (best === null || count > counts.get(best)!)) best = x
    }
    return best === null ? error(ErrorType.NA) : number(best)
  }),
  'STDEV.S': spread(true, true),
  'STDEV.P': spread(false, true),
  'VAR.S': spread(true, false),
  'VAR.P': spread(false, false),
  CONCAT: (subset) => subset.find((value) => value.isError()) ?? text(subset.map(displayText).join('')),
  ARRAYTOTEXT: (subset) => subset.find((value) => value.isError()) ?? text(subset.map(displayText).join(', ')),
  PERCENTOF: (subset, total) => {
    const part = numeric(subset)
    if (!Array.isArray(part)) return part
    const whole = numeric(total)
    if (!Array.isArray(whole)) return whole
    const denominator = sum(whole)
    return denominator === 0 ? error(ErrorType.DIV_BY_ZERO) : number(sum(part) / denominator)
  },
}
// Older names for the same aggregates.
NAMED.STDEV = NAMED['STDEV.S']
NAMED.STDEVP = NAMED['STDEV.P']
NAMED.VAR = NAMED['VAR.S']
NAMED.VARP = NAMED['VAR.P']
NAMED.MODE = NAMED['MODE.SNGL']

function fromLambda(lambda: LambdaValueObjectObject): Aggregator | null {
  const parameters = lambda.getLambdaPrivacyVarKeys().length
  if (parameters !== 1 && parameters !== 2) return null
  const asColumn = (values: BaseValueObject[]) => grid(values.length ? values.map((value) => [value]) : [[blank()]])
  return {
    label: 'CUSTOM',
    apply: (subset, total) => {
      const result = parameters === 1 ? lambda.execute(asColumn(subset)) : lambda.execute(asColumn(subset), asColumn(total))
      // An asynchronous body cannot be awaited from inside a synchronous aggregate.
      if (!('isValueObject' in result) || !result.isValueObject()) return error(ErrorType.VALUE)
      const value = scalar(result as BaseValueObject)
      return value.isNull() ? number(0) : value
    },
  }
}

/** Excel stores these prefixes in files; the engine may hand tokens over with them still attached. */
const normaliseToken = (token: string) => token.trim().toUpperCase().replace(/^(_XLFN\.|_XLWS\.|_XLETA\.)+/, '')

function aggregators(node: AstNode | undefined, getVariant: GetVariant): Aggregator[] | null {
  if (!node) return null
  const token = normaliseToken(node.getToken())
  if (NAMED[token] && node.getChildren().length === 0) return [{ label: token === 'PERCENTOF' ? '%' : token, apply: NAMED[token] }]
  if (token === 'HSTACK' || token === 'VSTACK') {
    const parts = node.getChildren().map((child) => aggregators(child, getVariant))
    return parts.some((part) => part === null) || parts.length === 0 ? null : parts.flatMap((part) => part!)
  }
  const variant = getVariant(node)
  if (variant && !variant.isReferenceObject() && (variant as BaseValueObject).isLambda()) {
    const aggregator = fromLambda(variant as LambdaValueObjectObject)
    return aggregator ? [aggregator] : null
  }
  return null
}

// ---------------------------------------------------------------------------
// Keys, ordering, arguments
// ---------------------------------------------------------------------------

/** Two cells group together when this matches. Text compares without regard to case, as in Excel. */
function keyOf(value: BaseValueObject): string {
  if (value.isNull()) return 'b:'
  if (value.isError()) return `e:${value.getValue()}`
  if (value.isNumber()) return `n:${value.getValue()}`
  if (value.isBoolean()) return `l:${value.getValue()}`
  return `s:${String(value.getValue()).toUpperCase()}`
}

const typeRank = (value: BaseValueObject) => (value.isNumber() ? 0 : value.isString() ? 1 : value.isBoolean() ? 2 : value.isError() ? 3 : 4)

/** Excel's sort order: numbers, then text (ignoring case), then logicals, then errors, blanks last. */
function compareValues(a: BaseValueObject, b: BaseValueObject): number {
  const rank = typeRank(a) - typeRank(b)
  if (rank !== 0) return rank
  if (a.isNumber()) return (a.getValue() as number) - (b.getValue() as number)
  if (a.isString()) return String(a.getValue()).toUpperCase().localeCompare(String(b.getValue()).toUpperCase())
  if (a.isBoolean()) return Number(a.getValue()) - Number(b.getValue())
  return 0
}

interface Table { rows: BaseValueObject[][]; width: number }

function table(variant: FunctionVariantType | null | undefined | void): Table | BaseValueObject {
  if (!variant) return error(ErrorType.VALUE)
  if (!variant.isReferenceObject() && (variant as BaseValueObject).isError()) return variant as BaseValueObject
  const rows = cells(variant)
  return { rows, width: rows[0].length }
}

function optionalInteger(node: AstNode | undefined, getVariant: GetVariant, fallback: number): number | BaseValueObject {
  const variant = node ? getVariant(node) : null
  if (!variant) return fallback
  const value = scalar(variant)
  if (value.isNull()) return fallback
  const n = toNumber(value)
  return isError(n) ? n : Math.trunc(n)
}

function integerList(node: AstNode | undefined, getVariant: GetVariant): number[] | BaseValueObject {
  const variant = node ? getVariant(node) : null
  if (!variant) return []
  const out: number[] = []
  for (const cell of cells(variant).flat()) {
    if (cell.isNull()) continue
    const n = toNumber(cell)
    if (isError(n)) return n
    if (Math.trunc(n) !== 0) out.push(Math.trunc(n))
  }
  return out
}

interface Headers { present: boolean; show: boolean }

/**
 * field_headers: 0 none, 1 present but hidden, 2 absent but generated, 3 present and shown.
 * Omitted: present when the first value is text and the second a number, and shown when
 * there is more than one row field or value column.
 */
function headerMode(mode: number | null, values: Table, levels: number): Headers | null {
  if (mode === null) {
    const first = values.rows[0]?.[0]
    const second = values.rows[1]?.[0]
    const present = Boolean(first?.isString() && second?.isNumber())
    return { present, show: present && levels > 1 }
  }
  if (mode < 0 || mode > 3) return null
  return { present: mode === 1 || mode === 3, show: mode >= 2 }
}

function fieldNames(source: Table, present: boolean, prefix: string): BaseValueObject[] {
  return Array.from({ length: source.width }, (_, i) => (present ? source.rows[0][i] : text(`${prefix} ${i + 1}`)))
}

/** Row indexes that take part: header row dropped, filtered-out rows dropped. */
function activeRows(count: number, headers: Headers, filter: Table | null): number[] | BaseValueObject {
  const start = headers.present ? 1 : 0
  // A filter built from the data columns may or may not include the header row; accept both.
  const offset = filter && filter.rows.length === count - start ? start : 0
  if (filter && filter.rows.length !== count - offset) return error(ErrorType.VALUE)
  const out: number[] = []
  for (let r = start; r < count; r++) {
    if (filter) {
      const keep = toBoolean(filter.rows[r - offset][0])
      if (isError(keep)) return keep
      if (!keep) continue
    }
    out.push(r)
  }
  return out
}

interface Group { key: BaseValueObject[]; rows: number[] }

function groupRows(source: Table, rows: number[], depth = source.width): Group[] {
  const groups = new Map<string, Group>()
  for (const r of rows) {
    const key = source.rows[r].slice(0, depth)
    const id = key.map(keyOf).join('\u0001')
    const group = groups.get(id)
    if (group) group.rows.push(r)
    else groups.set(id, { key, rows: [r] })
  }
  return [...groups.values()]
}

/**
 * Sorts groups by `order`: entry n (1-based) sorts on key field n when n is within the key,
 * otherwise on measure n - fields; negative means descending. Remaining key fields break ties.
 */
function sortGroups(groups: Group[], fields: number, order: number[], measure: (group: Group, index: number) => BaseValueObject): void {
  const plan = order.length ? order : Array.from({ length: fields }, (_, i) => i + 1)
  const cache = new Map<Group, Map<number, BaseValueObject>>()
  const measured = (group: Group, index: number) => {
    let row = cache.get(group)
    if (!row) cache.set(group, (row = new Map()))
    let value = row.get(index)
    if (!value) row.set(index, (value = measure(group, index)))
    return value
  }
  groups.sort((a, b) => {
    for (const entry of plan) {
      const index = Math.abs(entry) - 1
      const result = index < fields ? compareValues(a.key[index], b.key[index]) : compareValues(measured(a, index - fields), measured(b, index - fields))
      if (result !== 0) return entry < 0 ? -result : result
    }
    for (let i = 0; i < fields; i++) {
      const result = compareValues(a.key[i], b.key[i])
      if (result !== 0) return result
    }
    return 0
  })
}

const EMPTY = () => text('')

// ---------------------------------------------------------------------------
// GROUPBY
// ---------------------------------------------------------------------------

/** GROUPBY(row_fields, values, function, [field_headers], [total_depth], [sort_order], [filter_array], [field_relationship]) */
export class GroupBy extends BaseFunction {
  override minParams = 3
  override maxParams = 8
  override needsReferenceObject = true
  override needsAstChildren = true

  override calculateAst(children: AstNode[], getVariant: GetVariant): BaseValueObject {
    const rowFields = table(getVariant(children[0]))
    if (!('rows' in rowFields)) return rowFields
    const values = table(getVariant(children[1]))
    if (!('rows' in values)) return values
    if (rowFields.rows.length !== values.rows.length) return error(ErrorType.VALUE)
    const functions = aggregators(children[2], getVariant)
    if (!functions) return error(ErrorType.VALUE)

    const requested = optionalInteger(children[3], getVariant, -1)
    if (typeof requested !== 'number') return requested
    const totalDepth = optionalInteger(children[4], getVariant, 1)
    if (typeof totalDepth !== 'number') return totalDepth
    if (Math.abs(totalDepth) > 2) return error(ErrorType.VALUE)
    const order = integerList(children[5], getVariant)
    if (!Array.isArray(order)) return order
    const filterVariant = children[6] ? getVariant(children[6]) : null
    const filter = filterVariant && !(scalar(filterVariant).isNull() && cells(filterVariant).length === 1) ? table(filterVariant) : null
    if (filter && !('rows' in filter)) return filter

    // One output column per (value column, function); a matching number of each pairs them up instead.
    const paired = functions.length > 1 && functions.length === values.width
    const measures: Array<{ column: number; fn: Aggregator }> = []
    if (paired) functions.forEach((fn, i) => measures.push({ column: i, fn }))
    else for (let column = 0; column < values.width; column++) for (const fn of functions) measures.push({ column, fn })

    const headers = headerMode(requested === -1 ? null : requested, values, Math.max(rowFields.width, measures.length))
    if (!headers) return error(ErrorType.VALUE)
    const rows = activeRows(values.rows.length, headers, filter)
    if (!Array.isArray(rows)) return rows
    if (order.some((entry) => Math.abs(entry) > rowFields.width + measures.length)) return error(ErrorType.VALUE)

    const columnValues = (column: number, indexes: number[]) => indexes.map((r) => values.rows[r][column])
    const totals = measures.map(({ column }) => columnValues(column, rows))
    const aggregate = (indexes: number[]) => measures.map(({ column, fn }, i) => fn.apply(columnValues(column, indexes), totals[i]))

    const groups = groupRows(rowFields, rows)
    sortGroups(groups, rowFields.width, order, (group, index) => aggregate(group.rows)[index])

    const out: BaseValueObject[][] = []
    if (headers.show) out.push([...fieldNames(rowFields, headers.present, 'Row Field'), ...measures.map(({ column }) => fieldNames(values, headers.present, 'Value')[column])])
    if (functions.length > 1) out.push([...rowFields.rows[0].map(EMPTY), ...measures.map(({ fn }) => text(fn.label))])

    const body: BaseValueObject[][] = []
    const subtotals = Math.abs(totalDepth) === 2 && rowFields.width > 1
    const label = (name: BaseValueObject) => [name, ...Array.from({ length: rowFields.width - 1 }, EMPTY)]
    if (subtotals) {
      // Groups arrive sorted, so each first-level key forms one consecutive run.
      for (let i = 0; i < groups.length;) {
        let end = i
        while (end < groups.length && keyOf(groups[end].key[0]) === keyOf(groups[i].key[0])) end++
        const run = groups.slice(i, end)
        const detail = run.map((group) => [...group.key, ...aggregate(group.rows)])
        const subtotal = [...label(run[0].key[0]), ...aggregate(run.flatMap((group) => group.rows))]
        body.push(...(totalDepth < 0 ? [subtotal, ...detail] : [...detail, subtotal]))
        i = end
      }
    } else {
      for (const group of groups) body.push([...group.key, ...aggregate(group.rows)])
    }
    if (totalDepth !== 0) {
      const grand = [...label(text(subtotals ? 'Grand Total' : 'Total')), ...aggregate(rows)]
      if (totalDepth < 0) body.unshift(grand)
      else body.push(grand)
    }
    out.push(...body)
    return out.length ? grid(out) : error(ErrorType.CALC)
  }
}

// ---------------------------------------------------------------------------
// PIVOTBY
// ---------------------------------------------------------------------------

/**
 * PIVOTBY(row_fields, col_fields, values, function, [field_headers], [row_total_depth], [row_sort_order],
 *         [col_total_depth], [col_sort_order], [filter_array], [relative_to])
 */
export class PivotBy extends BaseFunction {
  override minParams = 4
  override maxParams = 11
  override needsReferenceObject = true
  override needsAstChildren = true

  override calculateAst(children: AstNode[], getVariant: GetVariant): BaseValueObject {
    const rowFields = table(getVariant(children[0]))
    if (!('rows' in rowFields)) return rowFields
    const columnFields = table(getVariant(children[1]))
    if (!('rows' in columnFields)) return columnFields
    const values = table(getVariant(children[2]))
    if (!('rows' in values)) return values
    const count = values.rows.length
    if (rowFields.rows.length !== count || columnFields.rows.length !== count) return error(ErrorType.VALUE)
    const functions = aggregators(children[3], getVariant)
    if (!functions || functions.length !== 1) return error(ErrorType.VALUE)
    const fn = functions[0]

    const requested = optionalInteger(children[4], getVariant, -1)
    if (typeof requested !== 'number') return requested
    const rowTotalDepth = optionalInteger(children[5], getVariant, 1)
    if (typeof rowTotalDepth !== 'number') return rowTotalDepth
    const rowOrder = integerList(children[6], getVariant)
    if (!Array.isArray(rowOrder)) return rowOrder
    const columnTotalDepth = optionalInteger(children[7], getVariant, 1)
    if (typeof columnTotalDepth !== 'number') return columnTotalDepth
    const columnOrder = integerList(children[8], getVariant)
    if (!Array.isArray(columnOrder)) return columnOrder
    const filterVariant = children[9] ? getVariant(children[9]) : null
    const filter = filterVariant && !(scalar(filterVariant).isNull() && cells(filterVariant).length === 1) ? table(filterVariant) : null
    if (filter && !('rows' in filter)) return filter
    const relativeTo = optionalInteger(children[10], getVariant, 0)
    if (typeof relativeTo !== 'number') return relativeTo
    if (relativeTo < 0 || relativeTo > 4 || Math.abs(rowTotalDepth) > 2 || Math.abs(columnTotalDepth) > 2) return error(ErrorType.VALUE)

    const headers = headerMode(requested === -1 ? null : requested, values, Math.max(rowFields.width, columnFields.width, values.width))
    if (!headers) return error(ErrorType.VALUE)
    const rows = activeRows(count, headers, filter)
    if (!Array.isArray(rows)) return rows
    const measureCount = values.width
    if (rowOrder.some((entry) => Math.abs(entry) > rowFields.width + measureCount)) return error(ErrorType.VALUE)
    if (columnOrder.some((entry) => Math.abs(entry) > columnFields.width + measureCount)) return error(ErrorType.VALUE)

    const rowGroups = groupRows(rowFields, rows)
    const columnGroups = groupRows(columnFields, rows)
    const all: Group = { key: [], rows }
    // Parents: the same group one key level up (everything, when there is only one level).
    const parentOf = (source: Table, group: Group) => {
      const depth = group.key.length - 1
      if (depth < 1) return rows
      const id = group.key.slice(0, depth).map(keyOf).join('\u0001')
      return rows.filter((r) => source.rows[r].slice(0, depth).map(keyOf).join('\u0001') === id)
    }
    const rowParents = new Map(rowGroups.map((group) => [group, parentOf(rowFields, group)]))
    const columnParents = new Map(columnGroups.map((group) => [group, parentOf(columnFields, group)]))

    const pick = (column: number, indexes: number[]) => indexes.map((r) => values.rows[r][column])
    const intersect = (a: number[], b: number[]) => {
      if (a === rows) return b
      if (b === rows) return a
      const members = new Set(b)
      return a.filter((r) => members.has(r))
    }
    /** One output cell: the rows in both groups, measured against the total `relative_to` names. */
    const cell = (rowGroup: Group, columnGroup: Group, measure: number): BaseValueObject => {
      const subset = intersect(rowGroup.rows, columnGroup.rows)
      if (subset.length === 0) return EMPTY()
      const base = [
        columnGroup.rows,
        rowGroup.rows,
        rows,
        intersect(rowGroup.rows, columnParents.get(columnGroup) ?? rows),
        intersect(rowParents.get(rowGroup) ?? rows, columnGroup.rows),
      ][relativeTo]
      return fn.apply(pick(measure, subset), pick(measure, base))
    }

    sortGroups(rowGroups, rowFields.width, rowOrder, (group, index) => cell(group, all, index))
    sortGroups(columnGroups, columnFields.width, columnOrder, (group, index) => cell(all, group, index))

    // Columns of the result, left to right: every column group (plus the total), each with one column per value.
    const columnTotal = columnTotalDepth !== 0
    const rowTotal = rowTotalDepth !== 0
    const acrossGroups: Array<Group | 'total'> = [...columnGroups]
    if (columnTotal) columnTotalDepth < 0 ? acrossGroups.unshift('total') : acrossGroups.push('total')
    const downGroups: Array<Group | 'total'> = [...rowGroups]
    if (rowTotal) rowTotalDepth < 0 ? downGroups.unshift('total') : downGroups.push('total')

    const out: BaseValueObject[][] = []
    const valueNames = fieldNames(values, headers.present, 'Value')
    const rowNames = fieldNames(rowFields, headers.present, 'Row Field')
    const headerRows = columnFields.width + (measureCount > 1 ? 1 : 0)
    for (let level = 0; level < headerRows; level++) {
      // Shown row-field names sit in the last header row, directly above the keys they label.
      const corner = headers.show && level === headerRows - 1 ? rowNames : rowFields.rows[0].map(EMPTY)
      const line = [...corner]
      for (const group of acrossGroups) {
        for (let m = 0; m < measureCount; m++) {
          if (level >= columnFields.width) line.push(valueNames[m])
          else if (group === 'total') line.push(level === 0 ? text('Total') : EMPTY())
          else line.push(group.key[level])
        }
      }
      out.push(line)
    }
    for (const down of downGroups) {
      const rowGroup = down === 'total' ? all : down
      const line = down === 'total' ? [text('Total'), ...Array.from({ length: rowFields.width - 1 }, EMPTY)] : [...down.key]
      for (const across of acrossGroups) {
        for (let m = 0; m < measureCount; m++) line.push(cell(rowGroup, across === 'total' ? all : across, m))
      }
      out.push(line)
    }
    return grid(out)
  }
}

const FUNCTION_PARAMETER = ['function', 'How to aggregate: a function name such as SUM, AVERAGE, COUNT, MAX, MIN, MEDIAN or PERCENTOF, or a LAMBDA taking the values of a group.', 'SUM'] as const
const HEADERS_PARAMETER = ['field_headers', '0 no headers, 1 headers present but not shown, 2 no headers but generate them, 3 headers present and shown. Detected when omitted.', '3', 'optional'] as const
const FILTER_PARAMETER = ['filter_array', 'A column of TRUE/FALSE values, one per data row, choosing the rows to include.', 'D2:D100>0', 'optional'] as const

export const groupPivotDescriptions = [
  describe(
    'GROUPBY',
    FunctionType.Lookup,
    'Groups rows by one or more fields and aggregates the values of each group.',
    [
      ['row_fields', 'The column or columns to group by.', 'A2:A100'],
      ['values', 'The column or columns to aggregate.', 'C2:C100'],
      [...FUNCTION_PARAMETER],
      [...HEADERS_PARAMETER],
      ['total_depth', '0 no totals, 1 grand total (default), 2 grand total and subtotals; negative puts totals first.', '1', 'optional'],
      ['sort_order', 'Column number(s) to sort by, counting row fields then values; negative sorts descending.', '-2', 'optional'],
      [...FILTER_PARAMETER],
      ['field_relationship', 'Accepted for compatibility; fields are always treated as a hierarchy.', '0', 'optional'],
    ],
  ),
  describe(
    'PIVOTBY',
    FunctionType.Lookup,
    'Groups values by row and column fields and aggregates them into a cross-tab.',
    [
      ['row_fields', 'The column or columns whose values become row headings.', 'A2:A100'],
      ['col_fields', 'The column or columns whose values become column headings.', 'B2:B100'],
      ['values', 'The column or columns to aggregate.', 'C2:C100'],
      [...FUNCTION_PARAMETER],
      [...HEADERS_PARAMETER],
      ['row_total_depth', '0 no row of totals, 1 totals at the bottom (default), -1 at the top.', '1', 'optional'],
      ['row_sort_order', 'Column number(s) to sort rows by, counting row fields then values; negative sorts descending.', '1', 'optional'],
      ['col_total_depth', '0 no column of totals, 1 totals at the right (default), -1 at the left.', '1', 'optional'],
      ['col_sort_order', 'Number(s) to sort columns by, counting column fields then values; negative sorts descending.', '1', 'optional'],
      [...FILTER_PARAMETER],
      ['relative_to', 'What PERCENTOF (or a two-parameter LAMBDA) compares with: 0 column totals (default), 1 row totals, 2 grand total, 3 parent column total, 4 parent row total.', '0', 'optional'],
    ],
  ),
]
