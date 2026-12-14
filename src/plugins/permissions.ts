/**
 * What a plugin may do, decided outside the plugin: which workbook API calls each permission
 * allows (enforced on the main thread, where the calls are carried out), installing and
 * updating (an update that asks for more permissions needs the user's consent again), which
 * workbook-carried plugins the user approved this session, and the network grant.
 *
 * Pure, apart from `NetworkGrants`' optional browser storage for "remember for this version".
 */
import type { BindSpec } from '../scripts/protocol'
import { addedPermissions, compareVersions, type PluginManifest, type PluginPermission } from './manifest'

// ------------------------------------------------------------------ workbook API calls

export type Access = 'meta' | 'read' | 'write'

/** Calls that describe a handle without reading the workbook's contents. */
const META_OPS = new Set([
  'range.getAddress', 'range.getRowCount', 'range.getColumnCount', 'range.getRowIndex', 'range.getColumnIndex',
  'sheet.getName', 'sheet.getId', 'sheet.getPosition', 'workbook.getName', 'workbook.getWorksheets', 'workbook.hasWorksheet',
])
const READ_OPS = new Set([
  'range.getValues', 'range.getValue', 'range.getTexts', 'range.getText', 'range.getFormulas', 'range.getFormula',
  'range.getNumberFormats', 'range.getFormat', 'workbook.calculate', 'workbook.getTestResults', 'workbook.getDataModel',
])
const WRITE_OPS = new Set([
  'range.setValues', 'range.setValue', 'range.setFormulas', 'range.setFormula', 'range.setFormat', 'range.clear',
  'range.merge', 'range.unmerge', 'range.sort', 'range.applyFilter', 'range.select',
  'sheet.setName', 'sheet.activate', 'sheet.delete', 'sheet.insertRows', 'sheet.deleteRows', 'sheet.insertColumns',
  'sheet.deleteColumns', 'sheet.freezePanes', 'sheet.setColumnWidth', 'sheet.setRowHeight', 'sheet.setTabColor', 'sheet.removeFilter',
])

/** The access a script API call needs; null for a call plugins may not make at all. */
export function opAccess(op: string): Access | null {
  if (META_OPS.has(op)) return 'meta'
  if (READ_OPS.has(op)) return 'read'
  if (WRITE_OPS.has(op)) return 'write'
  return null
}

/** The access binding a handle needs (adding a sheet is a change). */
export function bindAccess(spec: BindSpec): Access {
  return spec.kind === 'addSheet' ? 'write' : 'meta'
}

/** Null when allowed, otherwise the message the plugin's call fails with. */
export function refuseAccess(access: Access | null, permissions: readonly PluginPermission[], pluginName: string): string | null {
  const read = permissions.includes('read-workbook')
  const write = permissions.includes('write-workbook')
  if (access === null) return `The plugin "${pluginName}" called a workbook operation plugins cannot use.`
  if (access === 'meta' && (read || write)) return null
  if (access === 'read' && read) return null
  if (access === 'write' && write) return null
  if (access === 'write') return `The plugin "${pluginName}" may not change the workbook: it did not ask for the "Change your workbooks" permission.`
  return `The plugin "${pluginName}" may not read the workbook: it did not ask for the "Read your workbooks" permission.`
}

// ------------------------------------------------------------------ install and update

export type InstallPlan =
  | { kind: 'new'; added: PluginPermission[]; needsConsent: true }
  | { kind: 'update'; from: string; added: PluginPermission[]; removed: PluginPermission[]; needsConsent: boolean }
  | { kind: 'same'; message: string }
  | { kind: 'downgrade'; message: string }
  | { kind: 'conflict'; message: string }

/**
 * What installing `incoming` over `existing` (same id, same scope) means. A first install
 * always asks; an update asks again when it adds permissions; the same version with other
 * code, or an older version, is refused.
 */
export function planInstall(existing: Pick<PluginManifest, 'version' | 'permissions' | 'source'> | null, incoming: Pick<PluginManifest, 'version' | 'permissions' | 'source'>): InstallPlan {
  if (!existing) return { kind: 'new', added: [...incoming.permissions], needsConsent: true }
  const order = compareVersions(incoming.version, existing.version)
  if (order === 0) {
    return existing.source === incoming.source && JSON.stringify(existing.permissions) === JSON.stringify(incoming.permissions)
      ? { kind: 'same', message: `Version ${incoming.version} is already installed.` }
      : { kind: 'conflict', message: `A different plugin with version ${incoming.version} is already installed. Ask its author for a new version number.` }
  }
  if (order < 0) return { kind: 'downgrade', message: `Version ${existing.version} is installed; ${incoming.version} is older. Remove the plugin first to go back.` }
  const added = addedPermissions(existing.permissions, incoming.permissions)
  return { kind: 'update', from: existing.version, added, removed: existing.permissions.filter((p) => !incoming.permissions.includes(p)), needsConsent: added.length > 0 }
}

// ------------------------------------------------------------------ workbook plugins: approval

/** Identifies one plugin's code and permissions exactly. */
export function pluginFingerprint(manifest: Pick<PluginManifest, 'id' | 'version' | 'permissions' | 'source'>): string {
  return JSON.stringify([manifest.id, manifest.version, [...manifest.permissions].sort(), manifest.source])
}

/**
 * Which plugins carried by a workbook may run, this session only (never saved). A workbook
 * the user started here (src/security/provenance.ts) runs its plugins; any other (a file, a
 * backup, a shared workbook) waits until the user approves them on the trust bar, as scripts
 * do. Approval is per plugin and tied to its exact code and permissions: a changed plugin
 * (another version, more permissions, a collaborator's edit) waits again.
 */
export class PluginTrust {
  private readonly approved = new Map<string, Set<string>>()
  private readonly dismissed = new Map<string, string>()

  constructor(private readonly authoredHere: (unitId: string) => boolean) {}

  allowed(unitId: string, manifest: PluginManifest): boolean {
    return this.authoredHere(unitId) || !!this.approved.get(unitId)?.has(pluginFingerprint(manifest))
  }

  approve(unitId: string, manifests: readonly PluginManifest[]): void {
    let set = this.approved.get(unitId)
    if (!set) this.approved.set(unitId, (set = new Set()))
    for (const manifest of manifests) set.add(pluginFingerprint(manifest))
  }

  /** "Not now" on the bar for exactly these plugins. */
  dismiss(unitId: string, manifests: readonly PluginManifest[]): void {
    this.dismissed.set(unitId, manifests.map(pluginFingerprint).sort().join('\n'))
  }

  wasDismissed(unitId: string, manifests: readonly PluginManifest[]): boolean {
    return this.dismissed.get(unitId) === manifests.map(pluginFingerprint).sort().join('\n')
  }

  forget(unitId: string): void {
    this.approved.delete(unitId)
    this.dismissed.delete(unitId)
  }
}

// ------------------------------------------------------------------ network

/** Where "remember for this plugin version" is kept, per browser. */
export const NETWORK_STORAGE_KEY = 'spreadsheet.plugins.network'

export interface KeyValueStorage {
  getItem(key: string): string | null
  setItem(key: string, value: string): void
}

/** The key a network grant is stored under: id, version and source hash, so other code is asked again. */
export function networkKey(manifest: Pick<PluginManifest, 'id' | 'version'>, hash: string): string {
  return `${manifest.id}@${manifest.version}#${hash}`
}

/**
 * Network access for plugins: off until the user allows it. "Allow" holds for this session
 * (in memory); only with "Remember for this version" ticked is it kept in this browser, and
 * then only for exactly that id, version and source hash.
 */
export class NetworkGrants {
  private readonly session = new Set<string>()

  constructor(private readonly storage: KeyValueStorage | null = null) {}

  private remembered(): string[] {
    try {
      const raw = this.storage?.getItem(NETWORK_STORAGE_KEY)
      const parsed = raw ? (JSON.parse(raw) as unknown) : []
      return Array.isArray(parsed) ? parsed.filter((k): k is string => typeof k === 'string').slice(0, 500) : []
    } catch {
      return []
    }
  }

  private writeRemembered(keys: string[]): void {
    try {
      this.storage?.setItem(NETWORK_STORAGE_KEY, JSON.stringify(keys))
    } catch {
      // Storage full or blocked: the grant still holds for this session.
    }
  }

  allowed(key: string): boolean {
    return this.session.has(key) || this.remembered().includes(key)
  }

  isRemembered(key: string): boolean {
    return this.remembered().includes(key)
  }

  allow(key: string, remember: boolean): void {
    this.session.add(key)
    const keys = this.remembered().filter((k) => k !== key)
    if (remember) keys.push(key)
    this.writeRemembered(keys)
  }

  revoke(key: string): void {
    this.session.delete(key)
    const keys = this.remembered()
    if (keys.includes(key)) this.writeRemembered(keys.filter((k) => k !== key))
  }

  /** Forgets every grant for a plugin id (on removal). */
  forgetPlugin(id: string): void {
    for (const key of [...this.session]) if (key.startsWith(`${id}@`)) this.session.delete(key)
    const keys = this.remembered()
    const kept = keys.filter((k) => !k.startsWith(`${id}@`))
    if (kept.length !== keys.length) this.writeRemembered(kept)
  }
}
