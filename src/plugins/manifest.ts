/**
 * The plugin package format: one JSON manifest (`*.saplugin.json`) holding the plugin's
 * description, the permissions it asks for, what it adds (functions, commands, panels) and
 * its JavaScript source, which runs in the script sandbox (src/plugins/host.ts).
 *
 * Pure data and checks, no DOM and no Univer: used by the installer, the per-workbook store
 * (every manifest read from a file is checked again), the sandbox and the tests.
 *
 * Validation is strict: wrong types, sizes, patterns, unknown permissions, raw markup in
 * display text and icon path data outside a small SVG path grammar are refused; fields this
 * version does not know are ignored (dropped from the checked copy).
 */
import { checkSource } from '../scripts/sandbox'

export const PLUGIN_FORMAT = 'spreadsheet-app-plugin'
export const PLUGIN_FORMAT_VERSION = 1
export const PLUGIN_FILE_SUFFIX = '.saplugin.json'

/** Largest manifest file accepted (bytes of JSON text). */
export const MAX_MANIFEST_BYTES = 1024 * 1024
/** Largest plugin source (characters). */
export const MAX_SOURCE_CHARS = 512 * 1024

export type PluginPermission = 'read-workbook' | 'write-workbook' | 'network' | 'ui'
export const PERMISSIONS: readonly PluginPermission[] = ['read-workbook', 'write-workbook', 'network', 'ui']

/** `Start` is the Home tab's earlier name, still accepted. */
export type PluginTab = 'Home' | 'Start' | 'Insert' | 'Data' | 'Formulas' | 'Review' | 'View' | 'Developer' | 'Plugins'
export const PLUGIN_TABS: readonly PluginTab[] = ['Home', 'Start', 'Insert', 'Data', 'Formulas', 'Review', 'View', 'Developer', 'Plugins']

export interface PluginFunctionParam {
  name: string
  description: string
  optional: boolean
  /** Takes any number of values from here on (the last parameter only). */
  repeat: boolean
}

export interface PluginFunction {
  /** Name without the plugin's prefix, upper case (e.g. SLUG). */
  name: string
  description: string
  params: PluginFunctionParam[]
}

export interface PluginCommand {
  id: string
  title: string
  shortName: string
  /** 16×16 SVG path data (the `d` of a <path>), checked against `validIconPath`. */
  icon?: string
  tab: PluginTab
  tooltip: string
}

export interface PluginPanel {
  id: string
  title: string
}

export interface PluginManifest {
  format: typeof PLUGIN_FORMAT
  formatVersion: typeof PLUGIN_FORMAT_VERSION
  id: string
  name: string
  version: string
  author?: string
  description: string
  permissions: PluginPermission[]
  contributes: {
    functions: PluginFunction[]
    commands: PluginCommand[]
    panels: PluginPanel[]
  }
  source: string
}

export type ManifestResult = { ok: true; manifest: PluginManifest } | { ok: false; errors: string[] }

// ------------------------------------------------------------------ patterns and limits

/** Reverse-DNS: two to eight lower-case labels, e.g. com.example.texttools. */
const ID_RE = /^[a-z][a-z0-9-]{0,62}(?:\.[a-z][a-z0-9-]{0,62}){1,7}$/
const SEMVER_RE = /^(0|[1-9]\d{0,8})\.(0|[1-9]\d{0,8})\.(0|[1-9]\d{0,8})(?:-([0-9A-Za-z-]+(?:\.[0-9A-Za-z-]+)*))?$/
const FUNCTION_RE = /^[A-Za-z][A-Za-z0-9_]{0,47}$/
const PARAM_RE = /^[A-Za-z_][A-Za-z0-9_]{0,31}$/
const ITEM_ID_RE = /^[a-z][A-Za-z0-9-]{0,39}$/
/** Display text: letters, digits, spaces and plain punctuation; no markup characters. */
const NAME_RE = /^[\p{L}\p{N}][\p{L}\p{N} .,:;'’&()+\-_!?/#]*$/u
const AUTHOR_RE = /^[\p{L}\p{N}][\p{L}\p{N} .,'’&()+\-_@/]*$/u
/** Free text (descriptions, tooltips): printable text and line breaks, no markup characters. */
const MARKUP_RE = /[<>]/
// eslint-disable-next-line no-control-regex
const CONTROL_RE = /[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F\u2028\u2029\u202A-\u202E\u2066-\u2069]/

const LIMITS = {
  idLength: 128,
  name: 40,
  author: 80,
  description: 500,
  versionLength: 64,
  functions: 50,
  functionDescription: 300,
  params: 30,
  paramDescription: 200,
  commands: 20,
  commandTitle: 40,
  shortName: 20,
  tooltip: 120,
  panels: 5,
  panelTitle: 40,
  iconPath: 1000,
} as const

/** Prefixes plugins may not take (Excel's own namespaces and the app's). */
const RESERVED_PREFIXES = new Set(['RISK', 'XLFN', 'XLWS', 'XLPM', 'BIGSHEET', 'XLINK', 'AI', 'SQL', 'STOCK', 'TEXT', 'SHEET', 'FIELDVALUE'])

// ------------------------------------------------------------------ helpers

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value)
}

/** Display text check: a string of 1..max characters matching `pattern` (default: any text without markup). */
function text(errors: string[], what: string, value: unknown, max: number, pattern?: RegExp, optional = false): string | undefined {
  if (value === undefined && optional) return undefined
  if (typeof value !== 'string') {
    errors.push(`${what} must be text.`)
    return undefined
  }
  const trimmed = value.trim()
  if (!trimmed) {
    errors.push(`${what} must not be empty.`)
    return undefined
  }
  if (trimmed.length > max) {
    errors.push(`${what} is longer than ${max} characters.`)
    return undefined
  }
  if (CONTROL_RE.test(trimmed)) {
    errors.push(`${what} contains control characters.`)
    return undefined
  }
  if (MARKUP_RE.test(trimmed)) {
    errors.push(`${what} must be plain text (no < or >).`)
    return undefined
  }
  if (pattern && !pattern.test(trimmed)) {
    errors.push(`${what} contains characters that are not allowed.`)
    return undefined
  }
  return trimmed
}

function list(errors: string[], what: string, value: unknown, max: number): unknown[] {
  if (value === undefined) return []
  if (!Array.isArray(value)) {
    errors.push(`${what} must be a list.`)
    return []
  }
  if (value.length > max) {
    errors.push(`${what} has more than ${max} entries.`)
    return []
  }
  return value
}

/**
 * The function-name prefix of a plugin: the last label of its id, upper case, without
 * hyphens (com.example.texttools → TEXTTOOLS). Null when that is not a usable prefix.
 */
export function functionPrefix(id: string): string | null {
  const last = id.split('.').pop() ?? ''
  const prefix = last.replace(/-/g, '').toUpperCase()
  if (!/^[A-Z][A-Z0-9]{1,23}$/.test(prefix) || RESERVED_PREFIXES.has(prefix)) return null
  return prefix
}

/** The spreadsheet name of a plugin function: PREFIX.NAME. */
export function qualifiedFunctionName(manifest: Pick<PluginManifest, 'id'>, name: string): string {
  return `${functionPrefix(manifest.id) ?? 'PLUGIN'}.${name.toUpperCase()}`
}

// ------------------------------------------------------------------ icon path data

/** Arguments per path command. */
const PATH_ARGS: Record<string, number> = { M: 2, L: 2, H: 1, V: 1, C: 6, S: 4, Q: 4, T: 2, A: 7, Z: 0 }
const PATH_TOKEN = /([MmLlHhVvCcSsQqTtAaZz])|([-+]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][-+]?\d{1,2})?)|([\s,]+)/y

/**
 * Whether `d` is SVG path data for a 16×16 icon, in a tight grammar: only path commands,
 * numbers and separators; it starts with a move; each command has whole sets of arguments;
 * coordinates stay within -64..64 (arc flags 0 or 1). Nothing else (no markup, no
 * entities, no url(), no units) can get through.
 */
export function validIconPath(d: unknown): boolean {
  if (typeof d !== 'string' || !d.trim() || d.length > LIMITS.iconPath) return false
  const tokens: Array<{ command: string } | { number: number }> = []
  PATH_TOKEN.lastIndex = 0
  let at = 0
  while (at < d.length) {
    PATH_TOKEN.lastIndex = at
    const m = PATH_TOKEN.exec(d)
    if (!m || m.index !== at) return false
    if (m[1]) tokens.push({ command: m[1] })
    else if (m[2]) {
      const number = Number(m[2])
      if (!Number.isFinite(number) || Math.abs(number) > 64) return false
      tokens.push({ number })
    }
    at += m[0].length
  }
  if (!tokens.length || !('command' in tokens[0]) || tokens[0].command.toUpperCase() !== 'M') return false
  if (tokens.length > 600) return false
  let i = 0
  while (i < tokens.length) {
    const token = tokens[i]
    if (!('command' in token)) return false
    const upper = token.command.toUpperCase()
    const count = PATH_ARGS[upper]
    i++
    const args: number[] = []
    while (i < tokens.length && 'number' in tokens[i]) {
      args.push((tokens[i] as { number: number }).number)
      i++
    }
    if (count === 0) {
      if (args.length) return false
      continue
    }
    if (!args.length || args.length % count !== 0) return false
    if (upper === 'A') {
      for (let j = 0; j < args.length; j += 7) {
        if ((args[j + 3] !== 0 && args[j + 3] !== 1) || (args[j + 4] !== 0 && args[j + 4] !== 1)) return false
      }
    }
  }
  return true
}

// ------------------------------------------------------------------ versions

export function parseVersion(version: string): { major: number; minor: number; patch: number; pre: string | null } | null {
  const m = SEMVER_RE.exec(version)
  if (!m) return null
  return { major: Number(m[1]), minor: Number(m[2]), patch: Number(m[3]), pre: m[4] ?? null }
}

/** Semver order: negative when a < b, 0 when equal, positive when a > b. Invalid versions sort first. */
export function compareVersions(a: string, b: string): number {
  const x = parseVersion(a)
  const y = parseVersion(b)
  if (!x || !y) return (x ? 1 : 0) - (y ? 1 : 0)
  for (const key of ['major', 'minor', 'patch'] as const) if (x[key] !== y[key]) return x[key] - y[key]
  if (x.pre === y.pre) return 0
  if (x.pre === null) return 1
  if (y.pre === null) return -1
  const xs = x.pre.split('.')
  const ys = y.pre.split('.')
  for (let i = 0; i < Math.max(xs.length, ys.length); i++) {
    if (xs[i] === undefined) return -1
    if (ys[i] === undefined) return 1
    const xn = /^\d+$/.test(xs[i]) ? Number(xs[i]) : null
    const yn = /^\d+$/.test(ys[i]) ? Number(ys[i]) : null
    if (xn !== null && yn !== null && xn !== yn) return xn - yn
    if (xn !== null && yn === null) return -1
    if (xn === null && yn !== null) return 1
    if (xs[i] !== ys[i]) return xs[i] < ys[i] ? -1 : 1
  }
  return 0
}

// ------------------------------------------------------------------ the check

/** Checks a parsed manifest. The result's manifest is a fresh copy with only the known fields. */
export function validateManifest(input: unknown): ManifestResult {
  const errors: string[] = []
  if (!isRecord(input)) return { ok: false, errors: ['A plugin file must hold one JSON object.'] }
  if (input.format !== PLUGIN_FORMAT) errors.push(`This is not a plugin file (format must be "${PLUGIN_FORMAT}").`)
  if (input.formatVersion !== PLUGIN_FORMAT_VERSION) errors.push(`Plugin format version ${String(input.formatVersion)} is not supported (this app reads version ${PLUGIN_FORMAT_VERSION}).`)
  if (errors.length) return { ok: false, errors }

  let id: string | undefined
  if (typeof input.id !== 'string' || input.id.length > LIMITS.idLength || !ID_RE.test(input.id)) errors.push('id must be a reverse-DNS name in lower case, such as com.example.texttools.')
  else if (!functionPrefix(input.id)) errors.push('The last part of the id must start with a letter, have 2 to 24 letters or digits, and not be a reserved name (it becomes the function prefix).')
  else id = input.id
  const name = text(errors, 'name', input.name, LIMITS.name, NAME_RE)
  let version: string | undefined
  if (typeof input.version !== 'string' || input.version.length > LIMITS.versionLength || !parseVersion(input.version)) errors.push('version must be a semantic version such as 1.0.0.')
  else version = input.version
  const author = text(errors, 'author', input.author, LIMITS.author, AUTHOR_RE, true)
  const description = text(errors, 'description', input.description, LIMITS.description)

  const permissions: PluginPermission[] = []
  for (const p of list(errors, 'permissions', input.permissions ?? null, PERMISSIONS.length * 2)) {
    if (typeof p !== 'string' || !PERMISSIONS.includes(p as PluginPermission)) errors.push(`Unknown permission ${JSON.stringify(String(p)).slice(0, 40)}.`)
    else if (permissions.includes(p as PluginPermission)) errors.push(`Permission "${p}" is listed twice.`)
    else permissions.push(p as PluginPermission)
  }
  if (!Array.isArray(input.permissions)) errors.push('permissions must be a list (it may be empty).')

  const contributes = input.contributes === undefined ? {} : input.contributes
  if (!isRecord(contributes)) errors.push('contributes must be an object.')
  const c = isRecord(contributes) ? contributes : {}

  const prefix = id ? functionPrefix(id) : null
  const functions: PluginFunction[] = []
  for (const [i, raw] of list(errors, 'contributes.functions', c.functions, LIMITS.functions).entries()) {
    const where = `Function ${i + 1}`
    if (!isRecord(raw)) {
      errors.push(`${where} must be an object.`)
      continue
    }
    let fname = typeof raw.name === 'string' ? raw.name.trim() : ''
    // A name may be given with the plugin's own prefix ("TEXTTOOLS.SLUG").
    if (prefix && fname.toUpperCase().startsWith(`${prefix}.`)) fname = fname.slice(prefix.length + 1)
    if (!FUNCTION_RE.test(fname)) {
      errors.push(`${where}: name must start with a letter and have up to 48 letters, digits or _ (no dots).`)
      continue
    }
    fname = fname.toUpperCase()
    if (/^[A-Z]{1,3}\d+$/.test(fname)) errors.push(`${where}: ${fname} looks like a cell address.`)
    if (functions.some((f) => f.name === fname)) errors.push(`Function ${fname} is declared twice.`)
    const fdesc = raw.description === undefined ? '' : text(errors, `${where} description`, raw.description, LIMITS.functionDescription) ?? ''
    const params: PluginFunctionParam[] = []
    for (const [j, rawParam] of list(errors, `${where} params`, raw.params, LIMITS.params).entries()) {
      if (!isRecord(rawParam) || typeof rawParam.name !== 'string' || !PARAM_RE.test(rawParam.name)) {
        errors.push(`${where} parameter ${j + 1} needs a name of letters, digits or _.`)
        continue
      }
      const pdesc = rawParam.description === undefined ? '' : text(errors, `${where} parameter ${rawParam.name} description`, rawParam.description, LIMITS.paramDescription) ?? ''
      if (rawParam.optional !== undefined && typeof rawParam.optional !== 'boolean') errors.push(`${where} parameter ${rawParam.name}: optional must be true or false.`)
      if (rawParam.repeat !== undefined && typeof rawParam.repeat !== 'boolean') errors.push(`${where} parameter ${rawParam.name}: repeat must be true or false.`)
      params.push({ name: rawParam.name, description: pdesc, optional: rawParam.optional === true, repeat: rawParam.repeat === true })
    }
    if (params.slice(0, -1).some((p) => p.repeat)) errors.push(`${where}: only the last parameter may repeat.`)
    let seenOptional = false
    for (const p of params) {
      if (p.optional) seenOptional = true
      else if (seenOptional && !p.repeat) errors.push(`${where}: a required parameter cannot follow an optional one.`)
    }
    functions.push({ name: fname, description: fdesc, params })
  }

  const commands: PluginCommand[] = []
  for (const [i, raw] of list(errors, 'contributes.commands', c.commands, LIMITS.commands).entries()) {
    const where = `Command ${i + 1}`
    if (!isRecord(raw)) {
      errors.push(`${where} must be an object.`)
      continue
    }
    if (typeof raw.id !== 'string' || !ITEM_ID_RE.test(raw.id)) {
      errors.push(`${where}: id must start with a lower-case letter and have up to 40 letters, digits or -.`)
      continue
    }
    if (commands.some((cmd) => cmd.id === raw.id)) errors.push(`Command ${raw.id} is declared twice.`)
    const title = text(errors, `${where} title`, raw.title, LIMITS.commandTitle, NAME_RE)
    const shortName = text(errors, `${where} shortName`, raw.shortName, LIMITS.shortName, NAME_RE)
    const tooltip = text(errors, `${where} tooltip`, raw.tooltip, LIMITS.tooltip)
    let icon: string | undefined
    if (raw.icon !== undefined) {
      if (validIconPath(raw.icon)) icon = (raw.icon as string).trim()
      else errors.push(`${where}: icon must be 16×16 SVG path data (only path commands and numbers, such as "M2 2h12v12H2z").`)
    }
    let tab: PluginTab = 'Plugins'
    if (raw.tab !== undefined) {
      if (typeof raw.tab === 'string' && PLUGIN_TABS.includes(raw.tab as PluginTab)) tab = raw.tab as PluginTab
      else errors.push(`${where}: tab must be one of ${PLUGIN_TABS.join(', ')}.`)
    }
    if (title && shortName && tooltip) commands.push({ id: raw.id, title, shortName, tooltip, tab, ...(icon ? { icon } : {}) })
  }

  const panels: PluginPanel[] = []
  for (const [i, raw] of list(errors, 'contributes.panels', c.panels, LIMITS.panels).entries()) {
    const where = `Panel ${i + 1}`
    if (!isRecord(raw) || typeof raw.id !== 'string' || !ITEM_ID_RE.test(raw.id)) {
      errors.push(`${where}: id must start with a lower-case letter and have up to 40 letters, digits or -.`)
      continue
    }
    if (panels.some((p) => p.id === raw.id)) errors.push(`Panel ${raw.id} is declared twice.`)
    const title = text(errors, `${where} title`, raw.title, LIMITS.panelTitle, NAME_RE)
    if (title) panels.push({ id: raw.id, title })
  }
  if ((commands.length || panels.length) && !permissions.includes('ui')) errors.push('Commands and panels need the "ui" permission.')

  let source: string | undefined
  if (typeof input.source !== 'string' || !input.source.trim()) errors.push('source must be the plugin\'s JavaScript, as text.')
  else if (input.source.length > MAX_SOURCE_CHARS) errors.push(`source is larger than ${MAX_SOURCE_CHARS / 1024} KB.`)
  else {
    const problem = checkSource(input.source)
    if (problem) errors.push(`source line ${problem.line}: ${problem.message}`)
    else source = input.source
  }

  if (errors.length || !id || !name || !version || description === undefined || source === undefined) return { ok: false, errors: errors.length ? errors : ['The plugin file is incomplete.'] }
  return {
    ok: true,
    manifest: {
      format: PLUGIN_FORMAT,
      formatVersion: PLUGIN_FORMAT_VERSION,
      id,
      name,
      version,
      ...(author ? { author } : {}),
      description,
      permissions,
      contributes: { functions, commands, panels },
      source,
    },
  }
}

/** Reads a plugin file's text (size, JSON, then `validateManifest`). */
export function parseManifestText(textValue: string): ManifestResult {
  if (typeof textValue !== 'string') return { ok: false, errors: ['A plugin file must be text.'] }
  // Characters, not bytes, but the multiplier keeps the bound honest for non-ASCII text.
  if (textValue.length > MAX_MANIFEST_BYTES) return { ok: false, errors: [`The plugin file is larger than ${MAX_MANIFEST_BYTES / 1024 / 1024} MB.`] }
  let parsed: unknown
  try {
    parsed = JSON.parse(textValue)
  } catch {
    return { ok: false, errors: ['The plugin file is not valid JSON.'] }
  }
  return validateManifest(parsed)
}

// ------------------------------------------------------------------ plain language

export interface PermissionInfo {
  permission: PluginPermission
  label: string
  detail: string
  /** Shown highlighted: it can change or send away the user's data. */
  sensitive: boolean
}

export const PERMISSION_INFO: Record<PluginPermission, PermissionInfo> = {
  'read-workbook': { permission: 'read-workbook', label: 'Read your workbooks', detail: 'See cell values, formulas and sheet names of the workbook you are using it in.', sensitive: false },
  'write-workbook': { permission: 'write-workbook', label: 'Change your workbooks', detail: 'Change cells, formats and sheets when you use one of its commands. Each use is one step you can undo.', sensitive: true },
  network: { permission: 'network', label: 'Use the internet', detail: 'Send and receive data from websites. You decide each session (it is off until you allow it).', sensitive: true },
  ui: { permission: 'ui', label: 'Add buttons and panels', detail: 'Add ribbon buttons, commands and side panels.', sensitive: false },
}

/** Permissions in `next` that `previous` did not have. */
export function addedPermissions(previous: readonly PluginPermission[], next: readonly PluginPermission[]): PluginPermission[] {
  return next.filter((p) => !previous.includes(p))
}

/** SHA-256 of the plugin's source, hex (keys the "remember network" choice to exactly this code). */
export async function sourceHash(source: string): Promise<string> {
  const bytes = new TextEncoder().encode(source)
  const digest = await globalThis.crypto.subtle.digest('SHA-256', bytes)
  return [...new Uint8Array(digest)].map((b) => b.toString(16).padStart(2, '0')).join('')
}
