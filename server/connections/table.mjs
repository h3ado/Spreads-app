// @ts-check
/**
 * The normalised table every data connection returns, and the value rules both
 * sides share: the server uses them to detect and convert column types, the
 * browser to apply a type the user picked in the preview. Pure (no Node APIs),
 * so the browser bundle imports this file too.
 *
 *   { columns: [{ name, type }], rows: [[value, ...]], truncated }
 *
 * Values are JSON: numbers, booleans, null and strings. Dates travel as ISO text
 * (`2024-03-01`, `2024-03-01T09:30:00`) in columns typed `date` / `datetime`;
 * the browser turns them into date-formatted serial numbers.
 */

/** @typedef {'text' | 'number' | 'boolean' | 'date' | 'datetime'} ColumnType */
/** @typedef {string | number | boolean | null} Value */
/** @typedef {{ name: string, type: ColumnType }} Column */
/** @typedef {{ columns: Column[], rows: Value[][], truncated: boolean }} Table */

/** @type {ColumnType[]} */
export const COLUMN_TYPES = ['text', 'number', 'boolean', 'date', 'datetime']

const NUMBER = /^[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?$/
const DATE = /^(\d{4})-(\d{2})-(\d{2})$/
const DATETIME = /^(\d{4})-(\d{2})-(\d{2})[T ](\d{2}):(\d{2})(?::(\d{2})(\.\d+)?)?(Z|[+-]\d{2}(?::?\d{2})?)?$/

/**
 * A number written as text, or null. Values like "007" stay text (leading zeros
 * matter in codes), and so do numbers with more than 15 significant digits, which
 * a spreadsheet cannot hold exactly (IDs, big integers).
 * @param {string} text
 */
export function numberFromText(text) {
  const t = text.trim()
  if (!t || t.length > 40 || !NUMBER.test(t)) return null
  if (/^[+-]?0\d/.test(t)) return null
  const digits = t.replace(/[eE].*$/, '').replace(/[^0-9]/g, '').replace(/^0+/, '')
  if (digits.length > 15) return null
  const n = Number(t)
  return Number.isFinite(n) ? n : null
}

/** @param {string} text */
export function booleanFromText(text) {
  const t = text.trim().toLowerCase()
  return t === 'true' ? true : t === 'false' ? false : null
}

const pad = (/** @type {number} */ n, width = 2) => String(n).padStart(width, '0')

/**
 * ISO date or date-time text, normalised: `YYYY-MM-DD` for dates, `YYYY-MM-DDTHH:MM:SS[.sss]`
 * for date-times (a time zone offset is applied, giving UTC). Null when it is not one, or
 * not a real day (2024-02-30).
 * @param {string} text
 * @returns {{ type: 'date' | 'datetime', iso: string } | null}
 */
export function dateFromText(text) {
  const t = text.trim()
  let m = DATE.exec(t)
  if (m) {
    const [y, mo, d] = [Number(m[1]), Number(m[2]), Number(m[3])]
    const date = new Date(Date.UTC(y, mo - 1, d))
    if (date.getUTCFullYear() !== y || date.getUTCMonth() !== mo - 1 || date.getUTCDate() !== d) return null
    return { type: 'date', iso: t }
  }
  m = DATETIME.exec(t)
  if (!m) return null
  const [y, mo, d, h, mi, s] = [1, 2, 3, 4, 5, 6].map((i) => Number(m?.[i] ?? 0))
  if (h > 23 || mi > 59 || s > 59) return null
  const fraction = m[7] ? Number(m[7]) : 0
  let ms = Date.UTC(y, mo - 1, d, h, mi, s) + Math.round(fraction * 1000)
  const check = new Date(Date.UTC(y, mo - 1, d))
  if (check.getUTCFullYear() !== y || check.getUTCMonth() !== mo - 1 || check.getUTCDate() !== d) return null
  const zone = m[8]
  if (zone && zone !== 'Z') {
    const zm = /^([+-])(\d{2}):?(\d{2})?$/.exec(zone)
    if (!zm) return null
    const offset = (Number(zm[2]) * 60 + Number(zm[3] ?? 0)) * (zm[1] === '-' ? -1 : 1)
    ms -= offset * 60_000
  }
  return { type: 'datetime', iso: isoFromEpochMs(ms) }
}

/** @param {number} ms */
export function isoFromEpochMs(ms) {
  const date = new Date(ms)
  const base = `${pad(date.getUTCFullYear(), 4)}-${pad(date.getUTCMonth() + 1)}-${pad(date.getUTCDate())}T${pad(date.getUTCHours())}:${pad(date.getUTCMinutes())}:${pad(date.getUTCSeconds())}`
  const millis = date.getUTCMilliseconds()
  return millis ? `${base}.${pad(millis, 3)}` : base
}

/**
 * What a single value looks like.
 * @param {Value} value
 * @returns {ColumnType | null} null for empty
 */
export function typeOfValue(value) {
  if (value === null || value === '') return null
  if (typeof value === 'number') return 'number'
  if (typeof value === 'boolean') return 'boolean'
  if (numberFromText(value) !== null) return 'number'
  if (booleanFromText(value) !== null) return 'boolean'
  const date = dateFromText(value)
  return date ? date.type : 'text'
}

/**
 * The type of a column from its values: the one type every non-empty value has
 * (dates and date-times together make a date-time column), otherwise text.
 * @param {Iterable<Value>} values
 * @returns {ColumnType}
 */
export function inferType(values) {
  /** @type {ColumnType | null} */
  let found = null
  for (const value of values) {
    const type = typeOfValue(value)
    if (!type || type === found) continue
    if (!found) found = type
    else if ((found === 'date' && type === 'datetime') || (found === 'datetime' && type === 'date')) found = 'datetime'
    else return 'text'
  }
  return found ?? 'text'
}

/**
 * Converts a value to a column type. Values that do not fit stay as they are
 * (a stray "n/a" in a number column is kept as text), so nothing is lost.
 * @param {Value} value
 * @param {ColumnType} type
 * @returns {Value}
 */
export function coerce(value, type) {
  if (value === null || value === '') return null
  switch (type) {
    case 'text':
      return typeof value === 'string' ? value : typeof value === 'boolean' ? (value ? 'TRUE' : 'FALSE') : String(value)
    case 'number': {
      if (typeof value === 'number') return value
      if (typeof value === 'boolean') return value ? 1 : 0
      return numberFromText(value) ?? value
    }
    case 'boolean': {
      if (typeof value === 'boolean') return value
      if (typeof value === 'number') return value !== 0
      return booleanFromText(value) ?? value
    }
    case 'date':
    case 'datetime': {
      if (typeof value !== 'string') return value
      const date = dateFromText(value)
      return date ? date.iso : value
    }
  }
  return value
}

/**
 * Detects every column's type from its values and converts the rows in place.
 * Columns whose type is given in `fixed` keep it.
 * @param {Value[][]} rows
 * @param {string[]} names
 * @param {Record<string, ColumnType>} [fixed]
 * @returns {Column[]}
 */
export function typeColumns(rows, names, fixed = {}) {
  return names.map((name, c) => {
    const type = fixed[name] ?? inferType((function* () {
      for (const row of rows) yield row[c] ?? null
    })())
    for (const row of rows) {
      if (c < row.length) row[c] = coerce(row[c], type)
    }
    return { name, type }
  })
}

/**
 * Unique, non-empty column names: blanks become Column1, Column2…, repeats get " 2", " 3"…
 * @param {Array<string | null | undefined>} names
 */
export function uniqueNames(names) {
  const seen = new Set()
  return names.map((raw, i) => {
    const base = String(raw ?? '').trim() || `Column${i + 1}`
    let name = base
    for (let n = 2; seen.has(name.toLowerCase()); n++) name = `${base} ${n}`
    seen.add(name.toLowerCase())
    return name
  })
}

// ------------------------------------------------------------------ JSON

/**
 * Follows a JSON path to the array of records: `$.data.items`, `data.items`,
 * `data[0].rows`, `$['odd key'].rows`. An empty path means the document itself.
 * @param {unknown} doc
 * @param {string} [path]
 * @returns {unknown}
 */
export function followJsonPath(doc, path) {
  const p = (path ?? '').trim().replace(/^\$/, '')
  if (!p) return doc
  /** @type {Array<string | number>} */
  const steps = []
  const re = /\.([^.[\]]+)|\[(\d+)\]|\[(?:'([^']*)'|"([^"]*)")\]|^([^.[\]]+)/g
  let last = 0
  for (let m = re.exec(p); m; m = re.exec(p)) {
    if (m.index !== last) throw new Error(`The JSON path "${path}" could not be read.`)
    last = re.lastIndex
    if (m[2] !== undefined) steps.push(Number(m[2]))
    else steps.push(m[1] ?? m[3] ?? m[4] ?? m[5])
  }
  if (last !== p.length) throw new Error(`The JSON path "${path}" could not be read.`)
  let node = doc
  for (const step of steps) {
    if (node === null || typeof node !== 'object') throw new Error(`The JSON path "${path}" does not lead anywhere in this document.`)
    node = /** @type {Record<string | number, unknown>} */ (node)[step]
    if (node === undefined) throw new Error(`The JSON path "${path}" does not lead anywhere in this document.`)
  }
  return node
}

/**
 * Finds the records in a JSON document: the array at `path`, or, without a path,
 * the document if it is an array, else the first array property at the top level
 * (`{ "data": [...] }`).
 * @param {unknown} doc
 * @param {string} [path]
 * @returns {unknown[]}
 */
export function recordsOf(doc, path) {
  const node = followJsonPath(doc, path)
  if (Array.isArray(node)) return node
  if (!path && node && typeof node === 'object') {
    for (const value of Object.values(node)) if (Array.isArray(value)) return value
    return [node]
  }
  throw new Error(path ? `The JSON path "${path}" does not lead to a list.` : 'The JSON document has no list of records. Give the path to one.')
}

/**
 * Flattens one record: nested objects become dotted names (`address.city`),
 * arrays and other values JSON text.
 * @param {unknown} value
 * @param {string} prefix
 * @param {Map<string, Value>} out
 * @param {number} depth
 */
function flatten(value, prefix, out, depth) {
  if (value !== null && typeof value === 'object' && !Array.isArray(value) && depth < 8) {
    const entries = Object.entries(value)
    if (!entries.length && prefix) out.set(prefix, null)
    for (const [key, inner] of entries) flatten(inner, prefix ? `${prefix}.${key}` : key, out, depth + 1)
    return
  }
  const name = prefix || 'value'
  if (value === null || value === undefined) out.set(name, null)
  else if (typeof value === 'string' || typeof value === 'number' || typeof value === 'boolean') out.set(name, value)
  else out.set(name, JSON.stringify(value))
}

/**
 * Turns JSON records into a table: objects are flattened (columns in first-seen
 * order), arrays of arrays are rows (the first one the header when `header`),
 * plain values one column named "value". Stops after `maxRows`.
 * @param {unknown[]} records
 * @param {{ maxRows: number, header?: boolean }} options
 * @returns {Table}
 */
export function tableFromRecords(records, options) {
  const maxRows = options.maxRows
  const truncated = records.length > maxRows
  const slice = truncated ? records.slice(0, maxRows) : records
  if (slice.length && slice.every((record) => Array.isArray(record))) {
    const arrays = /** @type {unknown[][]} */ (slice)
    const width = arrays.reduce((max, row) => Math.max(max, row.length), 0)
    const header = options.header ? arrays[0] : null
    const body = header ? arrays.slice(1) : arrays
    const names = uniqueNames(Array.from({ length: width }, (_, i) => (header ? String(header[i] ?? '') : '')))
    const rows = body.map((row) => names.map((_, i) => scalar(row[i])))
    return { columns: typeColumns(rows, names), rows, truncated }
  }
  /** @type {Map<string, number>} */
  const index = new Map()
  /** @type {Map<string, Value>[]} */
  const flat = slice.map((record) => {
    const out = new Map()
    flatten(record, '', out, 0)
    for (const key of out.keys()) if (!index.has(key)) index.set(key, index.size)
    return out
  })
  const keys = [...index.keys()]
  const rows = flat.map((record) => keys.map((key) => record.get(key) ?? null))
  return { columns: typeColumns(rows, uniqueNames(keys)), rows, truncated }
}

/** @param {unknown} value @returns {Value} */
function scalar(value) {
  if (value === null || value === undefined) return null
  if (typeof value === 'string' || typeof value === 'number' || typeof value === 'boolean') return value
  return JSON.stringify(value)
}
