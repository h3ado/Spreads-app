/**
 * The user's own chart styles ("My styles") and the default style for new charts.
 * Like chart templates (src/charts/templates.ts) they are a user preference, kept in
 * the browser's localStorage, and can be exported to and imported from a JSON file.
 *
 * File format (version 1):
 *   { "kind": "chart-styles", "version": 1, "styles": [{ "name": "…", "values": { …ChartStyleValues } }] }
 * Imported files are validated field by field (readStyleValues strict); a file of
 * the wrong kind, a newer version, or too large is refused as a whole.
 */
import {
  BUILT_IN_STYLES, builtInStyle, type ChartStyleRef, type ChartStyleValues, cleanName, cloneValues, type NamedStyle, readStyleValues,
} from './model'

export const STYLE_FILE_KIND = 'chart-styles'
export const STYLE_FILE_VERSION = 1
const STORAGE_KEY = 'spreadsheet-app.chart-styles'
const DEFAULT_KEY = 'spreadsheet-app.chart-style-default'
/** Most styles kept or imported; a bigger file is not a style file someone made by hand. */
export const MAX_STYLES = 200
export const MAX_FILE_BYTES = 1_000_000

export interface UserStyle extends NamedStyle {
  createdAt: number
  updatedAt: number
}

export interface DefaultStyle {
  styleId: string
  followApp: boolean
}

export interface StyleStorage {
  getItem(key: string): string | null
  setItem(key: string, value: string): void
}

function storage(): StyleStorage | null {
  try {
    return typeof localStorage === 'undefined' ? null : localStorage
  } catch {
    return null
  }
}

const listeners = new Set<() => void>()
let version = 0

/** Called whenever My styles or the default change (the editor, the chart menu and Settings follow). */
export function onChartStyles(listener: () => void): () => void {
  listeners.add(listener)
  return () => listeners.delete(listener)
}

export function chartStylesVersion(): number {
  return version
}

function changed(): void {
  version += 1
  for (const listener of [...listeners]) listener()
}

export function newStyleId(): string {
  return `user-${Date.now().toString(36)}${Math.random().toString(36).slice(2, 8)}`
}

const USER_ID = /^user-[a-z0-9]{1,40}$/

/** Stored styles: whatever cannot be read is dropped. */
function readStored(raw: unknown): UserStyle[] {
  const list = raw && typeof raw === 'object' && Array.isArray((raw as { styles?: unknown }).styles) ? (raw as { styles: unknown[] }).styles : []
  const out: UserStyle[] = []
  const ids = new Set<string>()
  for (const item of list.slice(0, MAX_STYLES)) {
    if (!item || typeof item !== 'object') continue
    const { id, name, values, createdAt, updatedAt } = item as Record<string, unknown>
    const clean = cleanName(name)
    const read = readStyleValues(values)
    if (typeof id !== 'string' || !USER_ID.test(id) || ids.has(id) || !clean || !read) continue
    ids.add(id)
    out.push({
      id, name: clean, values: read,
      createdAt: typeof createdAt === 'number' ? createdAt : 0,
      updatedAt: typeof updatedAt === 'number' ? updatedAt : 0,
    })
  }
  return out
}

export function loadUserStyles(store: StyleStorage | null = storage()): UserStyle[] {
  try {
    const text = store?.getItem(STORAGE_KEY)
    return text ? readStored(JSON.parse(text)) : []
  } catch {
    return []
  }
}

export function saveUserStyles(styles: UserStyle[], store: StyleStorage | null = storage()): void {
  try {
    store?.setItem(STORAGE_KEY, JSON.stringify({ version: STYLE_FILE_VERSION, styles }))
  } catch {
    // Storage full or blocked: the styles stay for this session only.
  }
  changed()
}

/** A name not used yet: "Ocean copy", "Ocean copy (2)"… */
export function uniqueName(name: string, taken: Iterable<string>): string {
  const used = new Set([...taken].map((n) => n.toLowerCase()))
  const base = cleanName(name) || 'My style'
  if (!used.has(base.toLowerCase())) return base
  for (let i = 2; ; i++) {
    const next = `${base.slice(0, 54)} (${i})`
    if (!used.has(next.toLowerCase())) return next
  }
}

export function addUserStyle(name: string, values: ChartStyleValues, store: StyleStorage | null = storage(), now = Date.now()): UserStyle {
  const list = loadUserStyles(store)
  const style: UserStyle = { id: newStyleId(), name: uniqueName(name, list.map((s) => s.name)), values: cloneValues(values), createdAt: now, updatedAt: now }
  saveUserStyles([...list, style].slice(-MAX_STYLES), store)
  return style
}

export function updateUserStyle(id: string, change: { name?: string; values?: ChartStyleValues }, store: StyleStorage | null = storage(), now = Date.now()): UserStyle | null {
  const list = loadUserStyles(store)
  const index = list.findIndex((s) => s.id === id)
  if (index < 0) return null
  const others = list.filter((s) => s.id !== id).map((s) => s.name)
  const current = list[index]
  const next: UserStyle = {
    ...current,
    name: change.name !== undefined ? uniqueName(change.name, others) : current.name,
    values: change.values ? cloneValues(change.values) : current.values,
    updatedAt: now,
  }
  list[index] = next
  saveUserStyles(list, store)
  return next
}

export function duplicateStyle(source: NamedStyle, store: StyleStorage | null = storage()): UserStyle {
  return addUserStyle(`${source.name} copy`, source.values, store)
}

export function removeUserStyle(id: string, store: StyleStorage | null = storage()): UserStyle[] {
  const list = loadUserStyles(store).filter((s) => s.id !== id)
  saveUserStyles(list, store)
  // A deleted default falls back to Classic.
  if (loadDefaultStyle(store).styleId === id) saveDefaultStyle({ ...loadDefaultStyle(store), styleId: 'classic' }, store)
  return list
}

/** A built-in or user style by id. */
export function findStyle(id: string, store: StyleStorage | null = storage()): NamedStyle | null {
  return builtInStyle(id) ?? loadUserStyles(store).find((s) => s.id === id) ?? null
}

/** Built-in styles first, then the user's. */
export function allStyles(store: StyleStorage | null = storage()): NamedStyle[] {
  return [...BUILT_IN_STYLES, ...loadUserStyles(store)]
}

// ------------------------------------------------------------------ default

export function loadDefaultStyle(store: StyleStorage | null = storage()): DefaultStyle {
  try {
    const raw = JSON.parse(store?.getItem(DEFAULT_KEY) ?? 'null') as Partial<DefaultStyle> | null
    const styleId = typeof raw?.styleId === 'string' ? raw.styleId : 'classic'
    return { styleId: findStyle(styleId, store) ? styleId : 'classic', followApp: raw?.followApp !== false }
  } catch {
    return { styleId: 'classic', followApp: true }
  }
}

export function saveDefaultStyle(value: DefaultStyle, store: StyleStorage | null = storage()): void {
  try {
    store?.setItem(DEFAULT_KEY, JSON.stringify(value))
  } catch {
    // Ignored, as above.
  }
  changed()
}

/** The style a new chart starts with. */
export function defaultStyleRef(store: StyleStorage | null = storage()): ChartStyleRef {
  const { styleId, followApp } = loadDefaultStyle(store)
  const style = findStyle(styleId, store) ?? builtInStyle('classic')!
  return { id: style.id, values: cloneValues(style.values), followApp }
}

// ------------------------------------------------------------------ files

export function stylesToJson(styles: ReadonlyArray<NamedStyle>): string {
  return JSON.stringify({ kind: STYLE_FILE_KIND, version: STYLE_FILE_VERSION, styles: styles.map(({ name, values }) => ({ name, values })) }, null, 2)
}

export class StyleFileError extends Error {}

export interface ParsedStyleFile {
  styles: Array<{ name: string; values: ChartStyleValues }>
  /** Entries left out because a field was missing or wrong. */
  skipped: number
}

/** Reads a style file's text. Throws StyleFileError when the file as a whole is not one. */
export function parseStyleFile(text: string): ParsedStyleFile {
  if (text.length > MAX_FILE_BYTES) throw new StyleFileError('That file is too large to be a chart style file.')
  let raw: unknown
  try {
    raw = JSON.parse(text)
  } catch {
    throw new StyleFileError('That file is not JSON.')
  }
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) throw new StyleFileError('That file is not a chart style file.')
  const file = raw as Record<string, unknown>
  if (file.kind !== STYLE_FILE_KIND) throw new StyleFileError('That file is not a chart style file.')
  if (typeof file.version !== 'number' || !Number.isInteger(file.version) || file.version < 1) throw new StyleFileError('That chart style file has no valid version.')
  if (file.version > STYLE_FILE_VERSION) throw new StyleFileError('That chart style file was made by a newer version of Spreads.')
  if (!Array.isArray(file.styles)) throw new StyleFileError('That chart style file has no styles.')
  if (file.styles.length > MAX_STYLES) throw new StyleFileError(`That file has more than ${MAX_STYLES} styles.`)
  const styles: ParsedStyleFile['styles'] = []
  let skipped = 0
  for (const item of file.styles) {
    const entry = item && typeof item === 'object' && !Array.isArray(item) ? item as Record<string, unknown> : null
    const name = cleanName(entry?.name)
    const values = entry ? readStyleValues(entry.values, true) : null
    if (!name || !values || !entry || typeof entry.values !== 'object' || !Array.isArray((entry.values as { palette?: unknown }).palette)) {
      skipped++
      continue
    }
    styles.push({ name, values })
  }
  if (!styles.length) throw new StyleFileError('No usable chart styles were found in that file.')
  return { styles, skipped }
}

/** Adds the styles of a file to My styles (names made unique). Returns how many were added. */
export function importStyles(text: string, store: StyleStorage | null = storage(), now = Date.now()): { added: UserStyle[]; skipped: number } {
  const { styles, skipped } = parseStyleFile(text)
  const list = loadUserStyles(store)
  if (list.length + styles.length > MAX_STYLES) throw new StyleFileError(`My styles can hold ${MAX_STYLES} styles; delete some first.`)
  const added: UserStyle[] = []
  for (const style of styles) {
    const entry: UserStyle = { id: newStyleId(), name: uniqueName(style.name, [...list, ...added].map((s) => s.name)), values: style.values, createdAt: now, updatedAt: now }
    added.push(entry)
  }
  saveUserStyles([...list, ...added], store)
  return { added, skipped }
}
