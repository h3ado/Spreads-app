/**
 * The workbook's scripts as saved in the `SHEET_SCRIPTS_PLUGIN` resource.
 * Pure data and helpers: no Univer, no DOM.
 */

export const SCRIPTS_RESOURCE = 'SHEET_SCRIPTS_PLUGIN' as const

/**
 * A script language. Only JavaScript runs today; the runtime is written
 * against `ScriptLanguage` (src/scripts/languages.ts) so Python (Pyodide)
 * can be added as a second implementation.
 */
export type ScriptLanguageId = 'javascript' | 'python'

export interface ScriptEntry {
  id: string
  name: string
  language: ScriptLanguageId
  source: string
  /** Milliseconds since the epoch. */
  modified?: number
}

export interface ScriptsState {
  version: 1
  scripts: ScriptEntry[]
  /*
   * No permissions here. Whether scripts may use the network, and whether a
   * workbook's custom functions run at all, is the user's decision for this
   * session (src/scripts/trust.ts), never something a file, backup or
   * collaborator can set. An old `allowNetwork` flag in stored data is dropped.
   */
  /** Run timeout in seconds (default 30). */
  timeoutSeconds?: number
}

export const DEFAULT_TIMEOUT_SECONDS = 30

export function emptyScripts(): ScriptsState {
  return { version: 1, scripts: [] }
}

/**
 * Reads a stored value defensively: anything malformed is dropped, never thrown.
 * Capability flags (`allowNetwork` in older files) are never read.
 */
export function readScripts(value: unknown): ScriptsState {
  const state = emptyScripts()
  if (!value || typeof value !== 'object') return state
  const raw = value as Partial<ScriptsState>
  if (Array.isArray(raw.scripts)) {
    const seen = new Set<string>()
    for (const entry of raw.scripts) {
      if (!entry || typeof entry !== 'object') continue
      const e = entry as Partial<ScriptEntry>
      if (typeof e.name !== 'string' || typeof e.source !== 'string') continue
      let id = typeof e.id === 'string' && e.id ? e.id : newScriptId()
      while (seen.has(id)) id = newScriptId()
      seen.add(id)
      state.scripts.push({
        id,
        name: e.name,
        language: e.language === 'python' ? 'python' : 'javascript',
        source: e.source,
        ...(typeof e.modified === 'number' ? { modified: e.modified } : {}),
      })
    }
  }
  if (typeof raw.timeoutSeconds === 'number' && raw.timeoutSeconds > 0 && raw.timeoutSeconds <= 3600) state.timeoutSeconds = raw.timeoutSeconds
  return state
}

let counter = 0
export function newScriptId(): string {
  return `script-${Date.now().toString(36)}-${(++counter).toString(36)}${Math.random().toString(36).slice(2, 6)}`
}

/**
 * Script names double as button macro names and must be usable from a
 * form-control Button, so they follow VBA's rules: a letter, then letters,
 * digits or underscores, at most 64 characters.
 */
export function validScriptName(name: string): string | null {
  const trimmed = name.trim()
  if (!trimmed) return 'A script needs a name.'
  if (trimmed.length > 64) return 'Script names can be at most 64 characters.'
  if (!/^[A-Za-z][A-Za-z0-9_]*$/.test(trimmed)) return 'Use a letter, then letters, digits or underscores (no spaces).'
  return null
}

/** A free name such as "Script2" or "MyMacro_copy". */
export function uniqueName(base: string, taken: Iterable<string>): string {
  const names = new Set([...taken].map((n) => n.toLowerCase()))
  const clean = base.replace(/[^A-Za-z0-9_]/g, '_').replace(/^[^A-Za-z]+/, '') || 'Script'
  if (!names.has(clean.toLowerCase())) return clean
  const stem = clean.replace(/\d+$/, '')
  for (let i = 2; ; i++) {
    const candidate = `${stem}${i}`
    if (!names.has(candidate.toLowerCase())) return candidate
  }
}

export const NEW_SCRIPT_SOURCE = `/**
 * Runs when you press Run, or from a button whose macro is this script's name.
 * Every call on the workbook is async: await the ones whose result you need.
 * All changes a run makes are undone together with one Undo.
 * @param {Workbook} workbook
 */
async function main(workbook) {
  const sheet = workbook.getActiveWorksheet()
  const range = sheet.getRange('A1')
  await range.setValue('Hello from a script')
  console.log('Wrote', await range.getAddress())
}
`
