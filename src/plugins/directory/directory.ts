/**
 * The plugin directory (Developer › Plugins ▾ › Browse Plugins…): a curated index bundled with
 * the app (`index.json`, written by `node examples/plugins/build.mjs`) of first-party plugins
 * whose packages the app serves from its own origin (`public/plugins/`).
 *
 * Installing one fetches the package from this origin only, checks its size and SHA-256 against
 * the bundled index before reading it, checks that the manifest inside says what the index says
 * (id, version, permissions), and then goes through the normal install path and its consent step.
 * There is no remote directory and no fetching from other URLs (see docs/plugins.md, "A remote
 * directory, later", for how one would be added: a signed index).
 *
 * Pure apart from `fetchDirectoryPackage` (which takes its fetch and base URL as arguments).
 */
import { compareVersions, parseVersion, PERMISSIONS, type PluginManifest, type PluginPermission } from '../manifest'

export const DIRECTORY_FORMAT = 'spreadsheet-app-plugin-directory'
export const DIRECTORY_FORMAT_VERSION = 1
export const DIRECTORY_CATEGORIES = ['Data', 'Finance', 'Formatting', 'Utilities'] as const
export type DirectoryCategory = (typeof DIRECTORY_CATEGORIES)[number]

/** Largest package the directory may list (the manifest limit is 1 MB of text). */
export const MAX_PACKAGE_BYTES = 1024 * 1024

export interface DirectoryEntry {
  id: string
  name: string
  version: string
  author: string
  description: string
  category: DirectoryCategory
  permissions: PluginPermission[]
  /** Bare function names (shown with the plugin's prefix). */
  functions: string[]
  commands: string[]
  panels: string[]
  /** Path of the package relative to the app: `plugins/<id>.saplugin.json`. */
  package: string
  size: number
  sha256: string
}

export interface DirectoryIndex {
  plugins: DirectoryEntry[]
}

export type IndexResult = { ok: true; index: DirectoryIndex } | { ok: false; errors: string[] }

const ID_RE = /^[a-z][a-z0-9-]{0,62}(?:\.[a-z][a-z0-9-]{0,62}){1,7}$/
const TEXT_RE = /^[^<>\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F‪-‮⁦-⁩]*$/
const NAME_RE = /^[A-Za-z0-9_]{1,48}$/

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value)
}

function text(value: unknown, max: number): string | null {
  return typeof value === 'string' && value.trim() && value.length <= max && TEXT_RE.test(value) ? value : null
}

function list(value: unknown, max: number, item: (v: unknown) => string | null): string[] | null {
  if (!Array.isArray(value) || value.length > max) return null
  const out: string[] = []
  for (const v of value) {
    const ok = item(v)
    if (ok === null) return null
    out.push(ok)
  }
  return out
}

/** The package path the index may name for a plugin id: nothing else, so no other file or site. */
export function packagePathFor(id: string): string {
  return `plugins/${id}.saplugin.json`
}

/** Checks the bundled index strictly; a fresh copy with only the known fields. */
export function validateDirectoryIndex(input: unknown): IndexResult {
  const errors: string[] = []
  if (!isRecord(input) || input.format !== DIRECTORY_FORMAT) return { ok: false, errors: [`Not a plugin directory index (format must be "${DIRECTORY_FORMAT}").`] }
  if (input.formatVersion !== DIRECTORY_FORMAT_VERSION) return { ok: false, errors: [`Directory format version ${String(input.formatVersion)} is not supported.`] }
  if (!Array.isArray(input.plugins) || input.plugins.length > 200) return { ok: false, errors: ['plugins must be a list of at most 200 entries.'] }
  const plugins: DirectoryEntry[] = []
  const ids = new Set<string>()
  input.plugins.forEach((raw: unknown, i: number) => {
    const where = `Entry ${i + 1}`
    if (!isRecord(raw)) return errors.push(`${where} must be an object.`)
    const id = typeof raw.id === 'string' && raw.id.length <= 128 && ID_RE.test(raw.id) ? raw.id : null
    if (!id) return errors.push(`${where}: id must be a reverse-DNS name.`)
    if (ids.has(id)) return errors.push(`${where}: ${id} is listed twice.`)
    ids.add(id)
    const name = text(raw.name, 40)
    const author = text(raw.author, 80)
    const description = text(raw.description, 500)
    const version = typeof raw.version === 'string' && parseVersion(raw.version) ? raw.version : null
    const category = DIRECTORY_CATEGORIES.find((c) => c === raw.category) ?? null
    const permissions = list(raw.permissions, PERMISSIONS.length, (p) => (typeof p === 'string' && PERMISSIONS.includes(p as PluginPermission) ? p : null)) as PluginPermission[] | null
    const functions = list(raw.functions, 50, (f) => (typeof f === 'string' && NAME_RE.test(f) ? f : null))
    const commands = list(raw.commands, 20, (c) => text(c, 40))
    const panels = list(raw.panels, 5, (c) => text(c, 40))
    const size = typeof raw.size === 'number' && Number.isInteger(raw.size) && raw.size > 0 && raw.size <= MAX_PACKAGE_BYTES ? raw.size : null
    const sha256 = typeof raw.sha256 === 'string' && /^[0-9a-f]{64}$/.test(raw.sha256) ? raw.sha256 : null
    const pkg = raw.package === packagePathFor(id) ? raw.package : null
    const missing = Object.entries({ name, author, description, version, category, permissions, functions, commands, panels, size, sha256, package: pkg }).filter(([, v]) => v === null).map(([k]) => k)
    if (permissions && new Set(permissions).size !== permissions.length) missing.push('permissions (listed twice)')
    if (missing.length) return errors.push(`${where} (${id}): ${missing.join(', ')} missing or not allowed.`)
    plugins.push({ id, name: name!, author: author!, description: description!, version: version!, category: category!, permissions: permissions!, functions: functions!, commands: commands!, panels: panels!, package: pkg!, size: size!, sha256: sha256! })
  })
  return errors.length ? { ok: false, errors } : { ok: true, index: { plugins } }
}

export async function sha256Hex(bytes: Uint8Array | ArrayBuffer): Promise<string> {
  const digest = await globalThis.crypto.subtle.digest('SHA-256', bytes instanceof Uint8Array ? bytes.slice().buffer : bytes)
  return [...new Uint8Array(digest)].map((b) => b.toString(16).padStart(2, '0')).join('')
}

export type PackageCheck = { ok: true; text: string } | { ok: false; error: string }

/**
 * Checks a downloaded package against its index entry BEFORE anything reads it: exact size and
 * SHA-256, then valid UTF-8. A mismatch refuses the install.
 */
export async function checkPackageBytes(entry: Pick<DirectoryEntry, 'name' | 'size' | 'sha256'>, bytes: Uint8Array): Promise<PackageCheck> {
  if (bytes.byteLength !== entry.size) return { ok: false, error: `The package for “${entry.name}” is ${bytes.byteLength} bytes; the directory says ${entry.size}. It was not installed.` }
  if ((await sha256Hex(bytes)) !== entry.sha256) return { ok: false, error: `The package for “${entry.name}” does not match the directory's checksum (SHA-256). It was not installed.` }
  try {
    return { ok: true, text: new TextDecoder('utf-8', { fatal: true }).decode(bytes) }
  } catch {
    return { ok: false, error: `The package for “${entry.name}” is not UTF-8 text.` }
  }
}

/** The manifest inside a verified package must be the plugin the index describes. */
export function manifestMatchesEntry(manifest: Pick<PluginManifest, 'id' | 'version' | 'permissions'>, entry: Pick<DirectoryEntry, 'id' | 'version' | 'permissions' | 'name'>): string | null {
  if (manifest.id !== entry.id || manifest.version !== entry.version) return `The package for “${entry.name}” holds ${manifest.id} ${manifest.version}, not ${entry.id} ${entry.version}.`
  const a = [...manifest.permissions].sort().join(',')
  const b = [...entry.permissions].sort().join(',')
  if (a !== b) return `The package for “${entry.name}” asks for other permissions than the directory lists.`
  return null
}

/**
 * Fetches a directory package from the app's own origin (never anywhere else), with a size cap,
 * and checks it (`checkPackageBytes`). `base` is the page's base URL (document.baseURI).
 */
export async function fetchDirectoryPackage(entry: DirectoryEntry, fetcher: typeof fetch, base: string): Promise<PackageCheck> {
  let url: URL
  try {
    url = new URL(entry.package, base)
  } catch {
    return { ok: false, error: 'The package address is not valid.' }
  }
  if (url.origin !== new URL(base).origin || entry.package !== packagePathFor(entry.id) || url.search || url.hash) return { ok: false, error: 'Directory packages come only from this app.' }
  let response: Response
  try {
    response = await fetcher(url.href, { credentials: 'same-origin', cache: 'no-cache', redirect: 'error' })
  } catch {
    return { ok: false, error: `The package for “${entry.name}” could not be loaded. If you are offline, try again when you are back online.` }
  }
  if (!response.ok) return { ok: false, error: `The package for “${entry.name}” could not be loaded (${response.status}).` }
  const buffer = await response.arrayBuffer()
  if (buffer.byteLength > MAX_PACKAGE_BYTES) return { ok: false, error: 'The package is too large.' }
  return checkPackageBytes(entry, new Uint8Array(buffer))
}

export type DirectoryState =
  | { kind: 'available' }
  | { kind: 'installed'; version: string }
  | { kind: 'update'; from: string; to: string; addedPermissions: PluginPermission[] }
  /** A newer version than the directory's is installed (from a file): nothing to offer. */
  | { kind: 'newer'; version: string }

/** What the directory offers for an entry, given the installed copy (if any). */
export function directoryState(entry: Pick<DirectoryEntry, 'version' | 'permissions'>, installed: Pick<PluginManifest, 'version' | 'permissions'> | null): DirectoryState {
  if (!installed) return { kind: 'available' }
  const order = compareVersions(entry.version, installed.version)
  if (order === 0) return { kind: 'installed', version: installed.version }
  if (order < 0) return { kind: 'newer', version: installed.version }
  return { kind: 'update', from: installed.version, to: entry.version, addedPermissions: entry.permissions.filter((p) => !installed.permissions.includes(p)) }
}

/** Search and category filter for the browse dialog. */
export function filterEntries(entries: readonly DirectoryEntry[], query: string, category: DirectoryCategory | 'All'): DirectoryEntry[] {
  const words = query.toLowerCase().split(/\s+/).filter(Boolean)
  return entries.filter((e) => {
    if (category !== 'All' && e.category !== category) return false
    const hay = [e.name, e.description, e.category, e.id, ...e.functions, ...e.commands, ...e.panels].join(' ').toLowerCase()
    return words.every((w) => hay.includes(w))
  })
}
