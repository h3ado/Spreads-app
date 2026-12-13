/**
 * Linked data types (Excel's Stocks and Geography): the shape of what a cell
 * links to, the fields each type has, and how a field name typed in a formula
 * (`=A2.Price`, `=A2.[52 week high]`, `=FIELDVALUE(A2,"Price")`) finds one.
 *
 * A linked cell keeps its own value as the entity's display text ("France",
 * "Microsoft Corp (XNAS:MSFT)"), so sorting, copying and CSV see ordinary text.
 * The entity itself lives in the `SHEET_LINKED_DATA_PLUGIN` resource
 * (store.ts), keyed by sheet id and `row_column`. A cell whose text no longer
 * matches its entity's display text (typed over, sorted away) is not linked:
 * every reader checks `isLinkedValue`, so a stale entry is harmless and undo
 * brings the link back with the text.
 *
 * Pure: no engine, no DOM. Part of the formula worker bundle through
 * src/functions (FIELDVALUE).
 */

/** Name of the resource inside a saved workbook. Stored in files: never rename. */
export const LINKED_RESOURCE = 'SHEET_LINKED_DATA_PLUGIN'

export type LinkedType = 'stock' | 'geography'
export type FieldValue = number | string | null

export interface LinkedEntity {
  type: LinkedType
  /** Stable id: `XNAS:MSFT` for a stock, the ISO 3166 alpha-3 code for a country. */
  id: string
  /** The cell's text. */
  display: string
  /** Field values by their canonical name (see FIELDS). */
  fields: Record<string, FieldValue>
  /** When the fields were fetched or looked up (ms since 1970). */
  fetchedAt: number
  /** Where the fields come from, in words. */
  source?: string
  /** The date the figures describe, in words ("2023, approximate"). */
  asOf?: string
}

/** Linked cells of one sheet by `row_column`. */
export type SheetEntities = Record<string, LinkedEntity>

export interface LinkedState {
  version: 1
  sheets: Record<string, SheetEntities>
}

export const emptyLinkedState = (): LinkedState => ({ version: 1, sheets: {} })

export const cellKey = (row: number, column: number): string => `${row}_${column}`

export function parseCellKey(key: string): { row: number; column: number } | null {
  const match = /^(\d+)_(\d+)$/.exec(key)
  return match ? { row: Number(match[1]), column: Number(match[2]) } : null
}

// ------------------------------------------------------------------ fields

export type FieldKind = 'text' | 'number' | 'money' | 'percent' | 'datetime'

export interface FieldDef {
  name: string
  kind: FieldKind
  /** Other names a formula may use for it (case and spaces are ignored anyway). */
  aliases?: string[]
  /** Number format for a cell that shows this field (Insert Data). */
  format?: string
}

const STOCK_FIELDS: FieldDef[] = [
  { name: 'Name', kind: 'text' },
  { name: 'Ticker symbol', kind: 'text', aliases: ['Ticker', 'Symbol'] },
  { name: 'Exchange', kind: 'text' },
  { name: 'Price', kind: 'money', format: '#,##0.00' },
  { name: 'Change', kind: 'money', format: '#,##0.00;[Red]-#,##0.00' },
  { name: 'Change (%)', kind: 'percent', aliases: ['Change %', 'Change percent', 'ChangePercent'], format: '0.00%;[Red]-0.00%' },
  { name: 'Currency', kind: 'text' },
  { name: 'Market cap', kind: 'number', aliases: ['Market capitalization', 'MarketCap'], format: '#,##0' },
  { name: 'Volume', kind: 'number', format: '#,##0' },
  { name: '52 week high', kind: 'money', aliases: ['52-week high', 'High 52'], format: '#,##0.00' },
  { name: '52 week low', kind: 'money', aliases: ['52-week low', 'Low 52'], format: '#,##0.00' },
  { name: 'P/E', kind: 'number', aliases: ['PE', 'P/E ratio', 'PE ratio'], format: '0.00' },
  { name: 'Open', kind: 'money', format: '#,##0.00' },
  { name: 'High', kind: 'money', format: '#,##0.00' },
  { name: 'Low', kind: 'money', format: '#,##0.00' },
  { name: 'Previous close', kind: 'money', aliases: ['Prev close'], format: '#,##0.00' },
  { name: 'Last trade time', kind: 'datetime', format: 'yyyy-mm-dd hh:mm' },
]

const GEOGRAPHY_FIELDS: FieldDef[] = [
  { name: 'Name', kind: 'text', aliases: ['Country/region', 'Country'] },
  { name: 'Abbreviation', kind: 'text', aliases: ['ISO2', 'ISO 2', 'Code'] },
  { name: 'ISO3', kind: 'text', aliases: ['ISO 3', 'ISO alpha-3'] },
  { name: 'Capital/Major City', kind: 'text', aliases: ['Capital', 'Capital city', 'Major city'] },
  { name: 'Population', kind: 'number', format: '#,##0' },
  { name: 'Area', kind: 'number', aliases: ['Area (km²)', 'Area km2', 'Land area'], format: '#,##0' },
  { name: 'Currency code', kind: 'text', aliases: ['Currency'] },
  { name: 'Calling code', kind: 'number', aliases: ['Dialing code', 'Phone code'] },
  { name: 'Continent', kind: 'text', aliases: ['Region'] },
  { name: 'Official language', kind: 'text', aliases: ['Official languages', 'Language', 'Languages'] },
  { name: 'GDP', kind: 'number', aliases: ['Gross domestic product'], format: '#,##0' },
  { name: 'Source', kind: 'text' },
  { name: 'As of', kind: 'text', aliases: ['AsOf', 'Year'] },
]

export const FIELDS: Record<LinkedType, FieldDef[]> = { stock: STOCK_FIELDS, geography: GEOGRAPHY_FIELDS }

export const TYPE_LABELS: Record<LinkedType, string> = { stock: 'Stocks', geography: 'Geography' }

/** Field names compare without case, spaces, underscores, dashes and dots. */
export const foldField = (name: string): string => name.toLowerCase().replace(/[\s_.\-]+/g, '')

/** The definition a typed field name means for a type, or null. */
export function findField(type: LinkedType, name: string): FieldDef | null {
  const wanted = foldField(name)
  if (!wanted) return null
  for (const def of FIELDS[type]) {
    if (foldField(def.name) === wanted || def.aliases?.some((alias) => foldField(alias) === wanted)) return def
  }
  return null
}

export type FieldLookup = { ok: true; value: FieldValue; def: FieldDef | null } | { ok: false }

/** A field of an entity by a typed name: its type's fields first, then any extra field the entity carries. */
export function fieldValue(entity: LinkedEntity, name: string): FieldLookup {
  const def = findField(entity.type, name)
  if (def) return { ok: true, value: entity.fields[def.name] ?? null, def }
  const wanted = foldField(name)
  for (const [key, value] of Object.entries(entity.fields)) if (foldField(key) === wanted) return { ok: true, value, def: null }
  return { ok: false }
}

/** The fields an entity shows on its card, in its type's order, then any extra ones. */
export function entityFields(entity: LinkedEntity): Array<{ name: string; value: FieldValue; def: FieldDef | null }> {
  const defs = FIELDS[entity.type]
  const known = new Set(defs.map((def) => def.name))
  return [
    ...defs.filter((def) => def.name in entity.fields).map((def) => ({ name: def.name, value: entity.fields[def.name] ?? null, def })),
    ...Object.entries(entity.fields).filter(([name]) => !known.has(name)).map(([name, value]) => ({ name, value, def: null })),
  ]
}

/** How a field is written after the dot in a formula: bare when it is a plain word, else in brackets. */
export function fieldReference(name: string): string {
  return /^[A-Za-z_][A-Za-z0-9_]*$/.test(name) ? name : `[${name.replace(/]/g, "']").replace(/\[/g, "'[")}]`
}

/** Whether a cell value is the text its entity was linked with. */
export function isLinkedValue(entity: LinkedEntity | undefined, value: unknown): entity is LinkedEntity {
  return !!entity && typeof value === 'string' && value === entity.display
}

// ------------------------------------------------------------------ reading saved state

const isObject = (value: unknown): value is Record<string, unknown> => typeof value === 'object' && value !== null && !Array.isArray(value)

export function readEntity(raw: unknown): LinkedEntity | null {
  if (!isObject(raw)) return null
  const { type, id, display, fields, fetchedAt } = raw
  if (type !== 'stock' && type !== 'geography') return null
  if (typeof id !== 'string' || !id || typeof display !== 'string' || !display || !isObject(fields)) return null
  const clean: Record<string, FieldValue> = {}
  for (const [name, value] of Object.entries(fields)) {
    if (typeof value === 'string' || value === null || (typeof value === 'number' && Number.isFinite(value))) clean[name] = value
  }
  const entity: LinkedEntity = { type, id, display, fields: clean, fetchedAt: typeof fetchedAt === 'number' && Number.isFinite(fetchedAt) ? fetchedAt : 0 }
  if (typeof raw.source === 'string') entity.source = raw.source
  if (typeof raw.asOf === 'string') entity.asOf = raw.asOf
  return entity
}

export function readSheetEntities(raw: unknown): SheetEntities {
  const out: SheetEntities = {}
  if (!isObject(raw)) return out
  for (const [key, value] of Object.entries(raw)) {
    if (!parseCellKey(key)) continue
    const entity = readEntity(value)
    if (entity) out[key] = entity
  }
  return out
}

export function readLinkedState(raw: unknown): LinkedState {
  const state = emptyLinkedState()
  if (!isObject(raw) || !isObject(raw.sheets)) return state
  for (const [sheetId, cells] of Object.entries(raw.sheets)) {
    const entities = readSheetEntities(cells)
    if (Object.keys(entities).length) state.sheets[sheetId] = entities
  }
  return state
}

export const isEmptyLinkedState = (state: LinkedState): boolean => Object.values(state.sheets).every((cells) => Object.keys(cells).length === 0)

/** Number of linked cells in a state. */
export const countEntities = (state: LinkedState): number => Object.values(state.sheets).reduce((sum, cells) => sum + Object.keys(cells).length, 0)
