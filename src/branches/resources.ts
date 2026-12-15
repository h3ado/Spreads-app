/**
 * Plugin resources that hold keyed entries (defined names, data validation and conditional
 * format rules, comments, tables, drawings, notebooks…): how to list a resource's entries by
 * key and how to put a merged set of entries back into the same shape. The merge
 * (merge.ts) merges such resources entry by entry; any other resource is merged as a whole.
 * Pure.
 */

export type Json = unknown
type Obj = Record<string, unknown>

const isObj = (value: unknown): value is Obj => typeof value === 'object' && value !== null && !Array.isArray(value)

/** One resource's shape. */
export type KeyedSpec =
  /** `{ [key]: entry }` (defined names). */
  | { type: 'map' }
  /** `{ [sheetId]: entry[] }` with an id field (validation, conditional formats, comments, range protection). */
  | { type: 'sheet-array'; idField: string }
  /** `{ [sheetId]: entry }`: one entry per sheet (filters). */
  | { type: 'sheet-map' }
  /** `{ [sheetId]: { [field]: entry[] , ...} }` (tables). */
  | { type: 'sheet-field-array'; field: string; idField: string }
  /** `{ [sheetId]: { data: { [id]: entry }, order: id[] } }` (drawings: charts, pictures, shapes, slicers). */
  | { type: 'drawings' }
  /** `{ ..., [field]: entry[] }` with an id field (notebooks). */
  | { type: 'field-array'; field: string; idField: string }
  /** `{ ..., [field]: { [key]: entry } }` (per-sheet app settings). */
  | { type: 'field-map'; field: string }

export const KEYED_RESOURCES: Record<string, KeyedSpec> = {
  SHEET_DEFINED_NAME_PLUGIN: { type: 'map' },
  SHEET_DATA_VALIDATION_PLUGIN: { type: 'sheet-array', idField: 'uid' },
  SHEET_CONDITIONAL_FORMATTING_PLUGIN: { type: 'sheet-array', idField: 'cfId' },
  SHEET_UNIVER_THREAD_COMMENT_PLUGIN: { type: 'sheet-array', idField: 'id' },
  SHEET_RANGE_PROTECTION_PLUGIN: { type: 'sheet-array', idField: 'id' },
  SHEET_FILTER_PLUGIN: { type: 'sheet-map' },
  SHEET_TABLE_PLUGIN: { type: 'sheet-field-array', field: 'tables', idField: 'id' },
  SHEET_DRAWING_PLUGIN: { type: 'drawings' },
  SHEET_NOTEBOOK_PLUGIN: { type: 'field-array', field: 'notebooks', idField: 'id' },
  SHEET_PRINT_SETTINGS_PLUGIN: { type: 'field-map', field: 'sheets' },
  SHEET_SPARKLINE_PLUGIN: { type: 'field-map', field: 'sheets' },
  // Live scenario sets and saved tornados (src/finance/scenarios), merged set by set.
  SHEET_FIN_SCENARIOS_PLUGIN: { type: 'field-map', field: 'items' },
}

/** Entries by key, in the resource's own order; null when the value doesn't have the shape. */
export function entriesOf(spec: KeyedSpec, value: Json): Map<string, Json> | null {
  const out = new Map<string, Json>()
  if (value === null || value === undefined) return out
  if (!isObj(value)) return null
  switch (spec.type) {
    case 'map':
      for (const [key, entry] of Object.entries(value)) out.set(key, entry)
      return out
    case 'sheet-map':
      for (const [sheet, entry] of Object.entries(value)) out.set(sheet, entry)
      return out
    case 'sheet-array':
      for (const [sheet, list] of Object.entries(value)) {
        if (!Array.isArray(list)) return null
        list.forEach((entry, index) => out.set(`${sheet}/${isObj(entry) && entry[spec.idField] !== undefined ? String(entry[spec.idField]) : `#${index}`}`, entry))
      }
      return out
    case 'sheet-field-array':
      for (const [sheet, holder] of Object.entries(value)) {
        if (!isObj(holder)) return null
        const list = holder[spec.field]
        if (list !== undefined && !Array.isArray(list)) return null
        for (const [index, entry] of (list ?? []).entries()) out.set(`${sheet}/${isObj(entry) && entry[spec.idField] !== undefined ? String(entry[spec.idField]) : `#${index}`}`, entry)
      }
      return out
    case 'drawings':
      for (const [sheet, holder] of Object.entries(value)) {
        if (!isObj(holder) || !isObj(holder.data)) return null
        const order = Array.isArray(holder.order) ? holder.order.map(String) : []
        const ids = [...order.filter((key) => key in (holder.data as Obj)), ...Object.keys(holder.data).filter((key) => !order.includes(key))]
        for (const key of ids) out.set(`${sheet}/${key}`, (holder.data as Obj)[key])
      }
      return out
    case 'field-array': {
      const list = value[spec.field]
      if (list !== undefined && !Array.isArray(list)) return null
      for (const [index, entry] of (list ?? []).entries()) out.set(isObj(entry) && entry[spec.idField] !== undefined ? String(entry[spec.idField]) : `#${index}`, entry)
      return out
    }
    case 'field-map': {
      const map = value[spec.field]
      if (map !== undefined && !isObj(map)) return null
      for (const [key, entry] of Object.entries(map ?? {})) out.set(key, entry)
      return out
    }
  }
}

const splitKey = (key: string) => {
  const at = key.indexOf('/')
  return [key.slice(0, at), key.slice(at + 1)] as const
}

/**
 * The resource holding `entries` (in that order). `template` (the target side's value) gives
 * the fields that are not entries; per-sheet holders keep their other fields too.
 */
export function rebuild(spec: KeyedSpec, entries: Map<string, Json>, template: Json): Json {
  const base: Obj = isObj(template) ? structuredClone(template) : {}
  switch (spec.type) {
    case 'map':
    case 'sheet-map':
      return Object.fromEntries(entries)
    case 'sheet-array': {
      const out: Obj = {}
      for (const [key, entry] of entries) {
        const [sheet] = splitKey(key)
        ;((out[sheet] ??= []) as Json[]).push(entry)
      }
      return out
    }
    case 'sheet-field-array': {
      const out: Obj = {}
      for (const [sheet, holder] of Object.entries(base)) if (isObj(holder)) out[sheet] = { ...holder, [spec.field]: [] }
      for (const [key, entry] of entries) {
        const [sheet] = splitKey(key)
        const holder = (out[sheet] ??= { [spec.field]: [] }) as Obj
        ;((holder[spec.field] ??= []) as Json[]).push(entry)
      }
      return out
    }
    case 'drawings': {
      const out: Obj = {}
      for (const [key, entry] of entries) {
        const [sheet, id] = splitKey(key)
        const holder = (out[sheet] ??= { data: {}, order: [] }) as { data: Obj; order: string[] }
        holder.data[id] = entry
        holder.order.push(id)
      }
      return out
    }
    case 'field-array':
      return { ...base, [spec.field]: [...entries.values()] }
    case 'field-map':
      return { ...base, [spec.field]: Object.fromEntries(entries) }
  }
}

/** A short label for an entry in the conflict list: its name when it has one, else its key. */
export function entryLabel(resource: string, key: string, entry: Json): string {
  const kind: Record<string, string> = {
    SHEET_DEFINED_NAME_PLUGIN: 'Defined name',
    SHEET_DATA_VALIDATION_PLUGIN: 'Data validation rule',
    SHEET_CONDITIONAL_FORMATTING_PLUGIN: 'Conditional format rule',
    SHEET_UNIVER_THREAD_COMMENT_PLUGIN: 'Comment',
    SHEET_RANGE_PROTECTION_PLUGIN: 'Protected range',
    SHEET_FILTER_PLUGIN: 'Filter',
    SHEET_TABLE_PLUGIN: 'Table',
    SHEET_DRAWING_PLUGIN: 'Chart or picture',
    SHEET_NOTEBOOK_PLUGIN: 'Notebook',
    SHEET_PRINT_SETTINGS_PLUGIN: 'Print settings',
    SHEET_SPARKLINE_PLUGIN: 'Sparklines',
  }
  const named = isObj(entry) ? (entry.name ?? entry.title ?? entry.displayName) : undefined
  return `${kind[resource] ?? resource} ${typeof named === 'string' && named ? `"${named.slice(0, 60)}"` : key}`
}

/** JSON with object keys sorted, so equal values compare equal as text. */
export function stable(value: Json): string {
  if (value === undefined) return 'null'
  if (value === null || typeof value !== 'object') return JSON.stringify(value)
  if (Array.isArray(value)) return `[${value.map(stable).join(',')}]`
  const keys = Object.keys(value as Obj).filter((key) => (value as Obj)[key] !== undefined).sort()
  return `{${keys.map((key) => `${JSON.stringify(key)}:${stable((value as Obj)[key])}`).join(',')}}`
}
