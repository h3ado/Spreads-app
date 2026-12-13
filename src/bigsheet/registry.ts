/**
 * Which sheet names are data sheets, on whichever thread asks. The UI thread owns
 * the list (built from the workbook and the data store) and posts a copy to the
 * formula worker whenever it changes; the formula rewrite and `__BIGSHEET` read it.
 * Pure: no engine, no DOM.
 */

export interface RegistryEntry {
  unitId: string
  sheetId: string
  /** The tab's name as shown. */
  name: string
  /** Changes whenever the rows or columns behind the sheet change; part of every cached answer's key. */
  version: string
}

export const REGISTRY_MESSAGE = 'spreadsheet-app.bigsheet.registry'

let entries: RegistryEntry[] = []
let names = new Set<string>()
let generation = 0
const listeners = new Set<() => void>()

export function setRegistry(next: RegistryEntry[]): void {
  const same = next.length === entries.length && next.every((entry, i) => {
    const old = entries[i]
    return old.unitId === entry.unitId && old.sheetId === entry.sheetId && old.name === entry.name && old.version === entry.version
  })
  if (same) return
  entries = next.map((entry) => ({ ...entry }))
  names = new Set(entries.map((entry) => entry.name.toLowerCase()))
  generation++
  listeners.forEach((listener) => listener())
}

export function registry(): RegistryEntry[] {
  return entries
}

/** Bumped on every change, so caches of rewritten formula text know to start again. */
export function registryGeneration(): number {
  return generation
}

export function onRegistryChange(listener: () => void): () => void {
  listeners.add(listener)
  return () => listeners.delete(listener)
}

export function hasDataSheets(): boolean {
  return entries.length > 0
}

export function isDataSheetName(name: string): boolean {
  return names.has(name.toLowerCase())
}

/** The data sheet a formula in `unitId` means by `name` (another workbook's sheet of that name as a fallback). */
export function entryFor(unitId: string, name: string): RegistryEntry | null {
  const key = name.toLowerCase()
  return entries.find((entry) => entry.unitId === unitId && entry.name.toLowerCase() === key)
    ?? entries.find((entry) => entry.name.toLowerCase() === key)
    ?? null
}
