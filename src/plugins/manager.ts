/**
 * Installed plugins and the ones running (the lazy part of src/plugins/).
 *
 * Two scopes:
 * - "For me" (user): kept in this browser (src/plugins/user-store.ts), run with every
 *   workbook. Installed by the user through the consent dialog, so they run at start-up.
 * - "This workbook": kept in the workbook (src/plugins/store.ts) and saved with it. They run
 *   in a workbook the user started here; in any other (a file, a backup, a shared workbook)
 *   they wait for "Enable plugins" on the trust bar, per plugin and per exact code.
 *   A user plugin with the same id wins (the workbook's copy is "shadowed").
 *
 * Each running plugin has its own sandbox worker (src/plugins/host.ts). Network access is
 * given only when the plugin asks for it AND the user allowed it this session (or ticked
 * "remember for this version"). Functions are registered as PREFIX.NAME on both engines
 * (owner `plugin:<id>`; a clash with a built-in or another function is refused); commands
 * and panels become Univer commands, ribbon buttons (a group "Plugins: <name>" on the
 * declared tab, laid out by src/univer/ribbon-layout.ts) and so command palette entries.
 */
import { IDescriptionService } from '@univerjs/engine-formula'
import type { IconManager, IMenuManagerService } from '@univerjs/preset-sheets-core'
import type { FUniver, IDisposable, Injector } from '@univerjs/presets'
import { CommandType, ICommandService, IConfigService } from '@univerjs/presets'
import { createElement } from 'react'
import { recordError } from '../diagnostics'
import { describe, FunctionType } from '../functions/helpers'
import type { UdfInfo } from '../scripts/protocol'
import type { WorkerFactory } from '../scripts/runner'
import { attachScriptFunctionWorker, defineScriptFunctions, setScriptFunctionCaller, type UdfWorkerBridge } from '../scripts/udf-engine'
import { hideNotice, showNotice } from '../security/notice'
import { authoredHere, describeProvenance, provenanceOf } from '../security/provenance'
import { type DynamicRibbonGroup, RIBBON_TAB_KEYS, setDynamicRibbonGroups } from '../univer/ribbon-layout'
import { PluginRuntime, type StopKind } from './host'
import { PERMISSION_INFO, type PluginManifest, parseManifestText, sourceHash } from './manifest'
import type { PanelEvent, PanelUi } from './panel-schema'
import { type InstallPlan, type KeyValueStorage, NetworkGrants, networkKey, planInstall, pluginFingerprint, PluginTrust } from './permissions'
import type { WorkbookPluginsStore } from './store'
import type { PluginOrigin, UserPlugin, UserPluginStore } from './user-store'
import { validateDirectoryIndex, type DirectoryEntry, fetchDirectoryPackage, manifestMatchesEntry } from './directory/directory'
import BUNDLED_INDEX from './directory/index.json'
import { type SignatureStatus, verifyPackageSignature } from './directory/signature'
import { addTestPublisher, trustedPublishers } from './directory/trusted-keys'

export type PluginScope = 'user' | 'workbook'

export type PluginStatus = 'running' | 'loading' | 'stopped' | 'disabled' | 'waiting' | 'shadowed'

export interface PluginEntry {
  key: string
  scope: PluginScope
  manifest: PluginManifest
  enabled: boolean
  status: PluginStatus
  error: string | null
  network: { requested: boolean; allowed: boolean; remembered: boolean }
  /** Spreadsheet names of its functions that are registered. */
  functions: string[]
  /** Its function names refused because another function already has them. */
  clashes: string[]
  /** Where it came from (per-user plugins; workbook plugins travel with the workbook). */
  origin: PluginOrigin | null
}

export interface OpenPanel {
  key: string
  panelId: string
  title: string
  pluginName: string
  ui: PanelUi | null
  error: string | null
  busy: boolean
}

export type PrepareResult =
  | { ok: true; manifest: PluginManifest; plans: { user: InstallPlan; workbook: InstallPlan | null }; origin?: PluginOrigin; signature?: SignatureStatus }
  | { ok: false; errors: string[] }

export interface PluginManagerDeps {
  univerAPI: FUniver
  injector: Injector
  store: WorkbookPluginsStore
  userStore: UserPluginStore
  createWorker: WorkerFactory
  /** Where "remember network for this version" is kept (localStorage in the browser). */
  storage?: KeyValueStorage | null
  timeouts?: { loadMs?: number; invokeMs?: number; callMs?: number }
  /**
   * Univer's menu and icon services, and its BUTTON menu item type (src/plugins/runtime.ts).
   * Left out headless (tests): no ribbon, the commands still register.
   */
  ui?: { menus: IMenuManagerService; icons: IconManager; buttonType: number } | null
}

const NOTICE = 'plugins'

/** The bundled directory, checked once (a damaged index lists nothing, and says so in the console). */
const DIRECTORY = (() => {
  const result = validateDirectoryIndex(BUNDLED_INDEX)
  if (!result.ok) {
    console.warn('The plugin directory index is not valid:', result.errors.join(' '))
    return { plugins: [] as DirectoryEntry[] }
  }
  return result.index
})()
const NETWORK_NOTICE = 'plugins-network'
export const PLUGINS_TAB_ORDER = 7

const ownerOf = (key: string) => `plugin:${key}`
const safeKey = (text: string) => text.replace(/[^A-Za-z0-9-]/g, '_')
export const commandIdOf = (pluginId: string, commandId: string) => `plugin.${pluginId}.${commandId}`
export const panelCommandIdOf = (pluginId: string, panelId: string) => `plugin.${pluginId}.panel.${panelId}`

function permissionWords(manifest: PluginManifest): string {
  return manifest.permissions.length ? manifest.permissions.map((p) => PERMISSION_INFO[p].label.toLowerCase()).join(', ') : 'no permissions'
}

function optional<T>(injector: Injector, token: Parameters<Injector['get']>[0]): T | null {
  try {
    return injector.get(token) as T
  } catch {
    return null
  }
}

export class PluginManager {
  readonly trust = new PluginTrust((unitId) => authoredHere(unitId))
  readonly grants: NetworkGrants
  managerOpen = false
  browseOpen = false
  panel: OpenPanel | null = null
  private user: UserPlugin[] = []
  private readonly userReady: Promise<void>
  private readonly runtimes = new Map<string, { runtime: PluginRuntime; fingerprint: string; network: boolean }>()
  private readonly hashes = new Map<string, string>()
  private readonly registered = new Map<string, string>()
  private readonly clashes = new Map<string, string[]>()
  /** What was last asked to be registered per owner (names may then be refused as clashes). */
  private readonly asked = new Map<string, string>()
  private readonly commandDisposables = new Map<string, IDisposable[]>()
  private menuGroups = new Map<string, string>()
  private readonly iconKeys = new Set<string>()
  private readonly disposables: IDisposable[] = []
  private readonly listeners = new Set<() => void>()
  private readonly networkAsked = new Set<string>()
  private bridge: UdfWorkerBridge | null = null
  private chain: Promise<void> = Promise.resolve()
  private version = 0
  private disposed = false

  constructor(private readonly deps: PluginManagerDeps) {
    this.grants = new NetworkGrants(deps.storage ?? null)
    this.userReady = deps.userStore.list().then((list) => {
      this.user = list
    }, () => {
      this.user = []
    })
    const worker = (optional<IConfigService>(deps.injector, IConfigService)?.getConfig('rpc.main-thread.config') as { workerURL?: unknown } | undefined)?.workerURL
    if (typeof Worker !== 'undefined' && worker instanceof Worker) this.bridge = attachScriptFunctionWorker(worker)
    this.disposables.push(
      { dispose: deps.store.subscribe(() => this.reconcile()) },
      deps.univerAPI.addEvent(deps.univerAPI.Event.WorkbookCreated, () => {
        hideNotice(NOTICE)
        this.reconcile()
      }),
    )
    const icons = deps.ui?.icons
    if (icons) this.disposables.push(icons.register('plugin-default-icon', iconComponent('M2.5 6.5h3v-2a1.5 1.5 0 0 1 3 0v2h3v3h-2a1.5 1.5 0 0 0 0 3h2v2h-9z')))
  }

  // ------------------------------------------------------------------ change notification

  subscribe = (listener: () => void): (() => void) => {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  getVersion = (): number => this.version

  private bump(): void {
    this.version++
    for (const listener of [...this.listeners]) listener()
  }

  // ------------------------------------------------------------------ state

  unitId(): string | null {
    return this.deps.univerAPI.getActiveWorkbook()?.getId() ?? null
  }

  /** Settles once every pending change has been applied (tests, the dev hook). */
  async ready(): Promise<void> {
    await this.userReady
    let last: Promise<void>
    do {
      last = this.chain
      await last
    } while (last !== this.chain)
  }

  private networkFor(manifest: PluginManifest): boolean {
    const hash = this.hashes.get(manifest.source)
    return manifest.permissions.includes('network') && !!hash && this.grants.allowed(networkKey(manifest, hash))
  }

  /** Every installed plugin, user ones first, with what it is doing. */
  entries(): PluginEntry[] {
    const out: PluginEntry[] = []
    const unitId = this.unitId()
    const userIds = new Set(this.user.map((u) => u.manifest.id))
    const describeEntry = (key: string, scope: PluginScope, manifest: PluginManifest, enabled: boolean, waiting: boolean, shadowed: boolean): PluginEntry => {
      const running = this.runtimes.get(key)?.runtime
      const status: PluginStatus = shadowed ? 'shadowed' : !enabled ? 'disabled' : waiting ? 'waiting' : running?.state === 'running' ? 'running' : running?.state === 'stopped' ? 'stopped' : 'loading'
      const hash = this.hashes.get(manifest.source)
      const netKey = hash ? networkKey(manifest, hash) : ''
      return {
        key,
        scope,
        manifest,
        enabled,
        status,
        error: running?.error ?? null,
        network: { requested: manifest.permissions.includes('network'), allowed: !!netKey && this.grants.allowed(netKey), remembered: !!netKey && this.grants.isRemembered(netKey) },
        functions: JSON.parse(this.registered.get(ownerOf(key)) ?? '[]') as string[],
        clashes: this.clashes.get(key) ?? [],
        origin: scope === 'user' ? this.user.find((u) => u.manifest.id === manifest.id)?.origin ?? null : null,
      }
    }
    for (const u of this.user) out.push(describeEntry(`user:${u.manifest.id}`, 'user', u.manifest, u.enabled, false, false))
    if (unitId) {
      for (const p of this.deps.store.get(unitId).plugins) {
        out.push(describeEntry(`workbook:${p.manifest.id}`, 'workbook', p.manifest, p.enabled, !this.trust.allowed(unitId, p.manifest), userIds.has(p.manifest.id)))
      }
    }
    return out
  }

  entry(key: string): PluginEntry | undefined {
    return this.entries().find((e) => e.key === key)
  }

  runtime(key: string): PluginRuntime | null {
    return this.runtimes.get(key)?.runtime ?? null
  }

  // ------------------------------------------------------------------ install, update, remove

  /** Reads a plugin file and says what installing it in each scope would mean. */
  async prepare(text: string): Promise<PrepareResult> {
    await this.userReady
    const result = parseManifestText(text)
    if (!result.ok) return result
    const manifest = result.manifest
    const existingUser = this.user.find((u) => u.manifest.id === manifest.id)?.manifest ?? null
    const unitId = this.unitId()
    const existingWorkbook = unitId ? this.deps.store.get(unitId).plugins.find((p) => p.manifest.id === manifest.id)?.manifest ?? null : null
    return { ok: true, manifest, plans: { user: planInstall(existingUser, manifest), workbook: unitId ? planInstall(existingWorkbook, manifest) : null } }
  }

  /**
   * Installs (or updates) a checked manifest after the user agreed in the consent dialog.
   * `network`: allow its network access now (this session); `remember`: keep that for this exact version.
   * Returns an error message, or null.
   */
  async install(manifest: PluginManifest, scope: PluginScope, options: { network?: boolean; remember?: boolean; origin?: PluginOrigin } = {}): Promise<string | null> {
    await this.userReady
    const hash = await this.hashOf(manifest.source)
    if (scope === 'user') {
      const existing = this.user.find((u) => u.manifest.id === manifest.id)
      const plan = planInstall(existing?.manifest ?? null, manifest)
      if (plan.kind !== 'new' && plan.kind !== 'update') return plan.message
      const entry: UserPlugin = { manifest, enabled: true, installedAt: existing?.installedAt ?? Date.now(), ...(options.origin ? { origin: options.origin } : {}) }
      try {
        await this.deps.userStore.put(entry)
      } catch (error) {
        return `The plugin could not be saved in this browser: ${error instanceof Error ? error.message : String(error)}`
      }
      this.user = [...this.user.filter((u) => u.manifest.id !== manifest.id), entry]
    } else {
      const unitId = this.unitId()
      if (!unitId) return 'Open a workbook first.'
      const existing = this.deps.store.get(unitId).plugins.find((p) => p.manifest.id === manifest.id)
      const plan = planInstall(existing?.manifest ?? null, manifest)
      if (plan.kind !== 'new' && plan.kind !== 'update') return plan.message
      // The user just agreed to this exact plugin: it may run in this workbook.
      this.trust.approve(unitId, [manifest])
      this.deps.store.update(unitId, (state) => ({ ...state, plugins: [...state.plugins.filter((p) => p.manifest.id !== manifest.id), { manifest, enabled: true }] }))
    }
    if (manifest.permissions.includes('network') && options.network) this.grants.allow(networkKey(manifest, hash), options.remember === true)
    this.reconcile()
    await this.ready()
    return null
  }

  async remove(key: string): Promise<void> {
    const entry = this.entry(key)
    if (!entry) return
    if (entry.scope === 'user') {
      await this.deps.userStore.remove(entry.manifest.id).catch(() => undefined)
      this.user = this.user.filter((u) => u.manifest.id !== entry.manifest.id)
    } else {
      const unitId = this.unitId()
      if (unitId) this.deps.store.update(unitId, (state) => ({ ...state, plugins: state.plugins.filter((p) => p.manifest.id !== entry.manifest.id) }))
    }
    if (!this.entries().some((e) => e.manifest.id === entry.manifest.id)) this.grants.forgetPlugin(entry.manifest.id)
    this.reconcile()
    await this.ready()
  }

  async setEnabled(key: string, enabled: boolean): Promise<void> {
    const entry = this.entry(key)
    if (!entry || entry.enabled === enabled) return
    if (entry.scope === 'user') {
      const next: UserPlugin = { ...this.user.find((u) => u.manifest.id === entry.manifest.id)!, enabled }
      // The switch follows at once; the sandbox starts or stops just after.
      this.user = this.user.map((u) => (u.manifest.id === entry.manifest.id ? next : u))
      this.bump()
      await this.deps.userStore.put(next).catch(() => undefined)
    } else {
      const unitId = this.unitId()
      if (unitId) this.deps.store.update(unitId, (state) => ({ ...state, plugins: state.plugins.map((p) => (p.manifest.id === entry.manifest.id ? { ...p, enabled } : p)) }))
      this.bump()
    }
    this.reconcile()
    await this.ready()
  }

  /** Stops and starts a plugin again (after a crash, or to pick up a change). */
  async reload(key: string): Promise<void> {
    this.stopRuntime(key)
    this.reconcile()
    await this.ready()
  }

  /** The user's network choice for a plugin that asks for it. */
  async setNetwork(key: string, allow: boolean, remember = false): Promise<void> {
    const entry = this.entry(key)
    if (!entry?.network.requested) return
    const hash = await this.hashOf(entry.manifest.source)
    const k = networkKey(entry.manifest, hash)
    if (allow) this.grants.allow(k, remember)
    else this.grants.revoke(k)
    hideNotice(NETWORK_NOTICE)
    this.reconcile()
    await this.ready()
  }

  /** "Enable plugins" on the trust bar: approves the workbook's waiting plugins as they are now. */
  approveWorkbook(unitId = this.unitId()): void {
    if (!unitId) return
    this.trust.approve(unitId, this.deps.store.get(unitId).plugins.map((p) => p.manifest))
    hideNotice(NOTICE)
    this.reconcile()
  }

  // ------------------------------------------------------------------ commands and panels

  async runCommand(key: string, commandId: string): Promise<boolean> {
    const runtime = this.runtime(key)
    const entry = this.entry(key)
    if (!runtime || !entry) return false
    const outcome = await runtime.invoke('command', commandId)
    if (!outcome.ok && runtime.state === 'running') this.notify(`${entry.manifest.name}: ${outcome.error}`, 'error')
    return outcome.ok
  }

  async openPanel(key: string, panelId: string): Promise<boolean> {
    const runtime = this.runtime(key)
    const entry = this.entry(key)
    const spec = entry?.manifest.contributes.panels.find((p) => p.id === panelId)
    if (!runtime || !entry || !spec) return false
    this.panel = { key, panelId, title: spec.title, pluginName: entry.manifest.name, ui: null, error: null, busy: true }
    this.bump()
    void this.ensureUi()
    const outcome = await runtime.invoke('panel-open', panelId)
    if (this.panel?.key === key && this.panel.panelId === panelId) {
      this.panel = { ...this.panel, busy: false, ...(outcome.ok ? {} : { error: outcome.error }) }
      this.bump()
    }
    return outcome.ok
  }

  closePanel(): void {
    this.panel = null
    this.bump()
  }

  async panelEvent(event: PanelEvent): Promise<void> {
    const panel = this.panel
    const runtime = panel ? this.runtime(panel.key) : null
    if (!panel || !runtime) return
    this.panel = { ...panel, busy: true }
    this.bump()
    const outcome = await runtime.invoke('panel-event', panel.panelId, event)
    if (this.panel?.key === panel.key && this.panel.panelId === panel.panelId) {
      this.panel = { ...this.panel, busy: false, ...(outcome.ok ? {} : { error: outcome.error }) }
      this.bump()
    }
  }

  private onPanel(key: string, panelId: string, result: { ok: true; ui: PanelUi } | { ok: false; error: string }): void {
    if (this.panel?.key !== key || this.panel.panelId !== panelId) return
    this.panel = result.ok ? { ...this.panel, ui: result.ui, error: null } : { ...this.panel, error: `The plugin's panel was refused: ${result.error}` }
    this.bump()
  }

  // ------------------------------------------------------------------ the directory and signed files

  /** The bundled directory (src/plugins/directory/index.json), checked; empty if it is damaged. */
  directory(): DirectoryEntry[] {
    return DIRECTORY.plugins
  }

  /** The installed copy of a plugin id that counts for updates: yours, else this workbook's. */
  installedManifest(id: string): PluginManifest | null {
    const user = this.user.find((u) => u.manifest.id === id)?.manifest
    if (user) return user
    const unitId = this.unitId()
    return unitId ? this.deps.store.get(unitId).plugins.find((p) => p.manifest.id === id)?.manifest ?? null : null
  }

  /**
   * Fetches a directory plugin from this app's origin, checks it against the bundled index
   * (size, SHA-256, then id, version and permissions), and says what installing it means. The
   * caller shows the usual consent step; nothing is installed here.
   */
  async prepareFromDirectory(id: string, fetcher: typeof fetch = fetch, base = typeof document !== 'undefined' ? document.baseURI : 'http://localhost/'): Promise<PrepareResult> {
    const entry = this.directory().find((e) => e.id === id)
    if (!entry) return { ok: false, errors: ['That plugin is not in the directory.'] }
    const checked = await fetchDirectoryPackage(entry, fetcher, base)
    if (!checked.ok) return { ok: false, errors: [checked.error] }
    const prepared = await this.prepare(checked.text)
    if (!prepared.ok) return prepared
    const mismatch = manifestMatchesEntry(prepared.manifest, entry)
    if (mismatch) return { ok: false, errors: [mismatch] }
    return { ...prepared, origin: { kind: 'directory' } }
  }

  /**
   * Reads a plugin file chosen by the user and checks its signature: "verified" against the
   * trusted publishers, "unverified" (installable after an extra confirmation), or refused when a
   * trusted publisher's signature does not match (the file was changed after signing).
   */
  async prepareFile(text: string): Promise<PrepareResult> {
    const prepared = await this.prepare(text)
    if (!prepared.ok) return prepared
    let parsed: unknown = null
    try {
      parsed = JSON.parse(text)
    } catch {
      // prepare() already refused text that is not JSON.
    }
    const signature = await verifyPackageSignature(parsed, trustedPublishers())
    if (signature.status === 'invalid') return { ok: false, errors: [signature.reason] }
    return { ...prepared, signature, origin: signature.status === 'verified' ? { kind: 'signed', publisher: signature.publisher } : { kind: 'file' } }
  }

  /** Tests only (callers check `testHooks()`): trust a publisher key generated for the test run. */
  trustTestPublisher(name: string, publicKey: string): void {
    addTestPublisher({ name, publicKey })
  }

  openBrowser(): void {
    this.browseOpen = true
    this.managerOpen = false
    this.bump()
    void this.ensureUi()
  }

  closeBrowser(): void {
    this.browseOpen = false
    this.bump()
  }

  // ------------------------------------------------------------------ manager dialog

  openManager(): void {
    this.browseOpen = false
    this.managerOpen = true
    this.bump()
    void this.ensureUi()
  }

  closeManager(): void {
    this.managerOpen = false
    this.bump()
  }

  private mounting: Promise<void> | null = null
  private unmount: (() => void) | null = null

  private ensureUi(): Promise<void> {
    if (typeof document === 'undefined') return Promise.resolve()
    this.mounting ??= import('./ui/mount').then(({ mountPluginsUi }) => {
      if (!this.disposed) this.unmount = mountPluginsUi(this)
    })
    return this.mounting
  }

  // ------------------------------------------------------------------ running what is wanted

  private async hashOf(source: string): Promise<string> {
    let hash = this.hashes.get(source)
    if (!hash) {
      hash = await sourceHash(source)
      this.hashes.set(source, hash)
    }
    return hash
  }

  /** Brings the running plugins, functions, buttons and bars in line with what is installed. Queued. */
  reconcile(): void {
    this.chain = this.chain.then(() => this.reconcileNow()).catch((error) => {
      recordError('plugin', error, { prefix: 'Plugins could not be updated:' })
    })
  }

  private stopRuntime(key: string): void {
    const entry = this.runtimes.get(key)
    if (!entry) return
    this.runtimes.delete(key)
    entry.runtime.stop()
    if (this.panel?.key === key) this.panel = null
  }

  private async reconcileNow(): Promise<void> {
    if (this.disposed) return
    await this.userReady
    const unitId = this.unitId()
    const desired = new Map<string, PluginManifest>()
    const userIds = new Set(this.user.map((u) => u.manifest.id))
    for (const u of this.user) if (u.enabled) desired.set(`user:${u.manifest.id}`, u.manifest)
    const waiting: PluginManifest[] = []
    if (unitId) {
      for (const p of this.deps.store.get(unitId).plugins) {
        if (!p.enabled || userIds.has(p.manifest.id)) continue
        if (!this.trust.allowed(unitId, p.manifest)) {
          waiting.push(p.manifest)
          continue
        }
        desired.set(`workbook:${p.manifest.id}`, p.manifest)
      }
    }
    for (const manifest of [...desired.values(), ...waiting]) await this.hashOf(manifest.source)

    // Stop what is no longer wanted, or changed (code, permissions, network).
    for (const [key, running] of [...this.runtimes]) {
      const manifest = desired.get(key)
      if (!manifest || running.fingerprint !== pluginFingerprint(manifest) || running.network !== this.networkFor(manifest)) this.stopRuntime(key)
    }
    // Start what is wanted and not running.
    const starts: Promise<unknown>[] = []
    for (const [key, manifest] of desired) {
      if (this.runtimes.has(key)) continue
      const runtime = this.createRuntime(key, manifest)
      this.runtimes.set(key, { runtime, fingerprint: pluginFingerprint(manifest), network: this.networkFor(manifest) })
      setScriptFunctionCaller((name, args) => {
        const current = this.runtimes.get(key)?.runtime
        return current ? current.callFunction(name, args) : Promise.reject(new Error('The plugin is not running.'))
      }, ownerOf(key))
      starts.push(runtime.start())
    }
    await Promise.all(starts)
    if (this.disposed) return

    const changed = await this.syncFunctions()
    this.syncCommands()
    this.showBars(unitId, waiting)
    if (changed) {
      try {
        this.deps.univerAPI.getFormula().executeCalculation()
      } catch {
        // No formula engine (a test without one).
      }
    }
    this.bump()
  }

  private createRuntime(key: string, manifest: PluginManifest): PluginRuntime {
    const t = this.deps.timeouts ?? {}
    return new PluginRuntime({
      manifest,
      network: this.networkFor(manifest),
      createWorker: this.deps.createWorker,
      api: this.deps.univerAPI,
      injector: this.deps.injector,
      unitId: () => this.unitId(),
      loadTimeoutMs: t.loadMs,
      invokeTimeoutMs: t.invokeMs,
      callTimeoutMs: t.callMs,
      onPanel: (panelId, result) => this.onPanel(key, panelId, result),
      onStopped: (kind, message) => this.onStopped(key, manifest, kind, message),
    })
  }

  private onStopped(key: string, manifest: PluginManifest, kind: StopKind, message: string): void {
    // The log entry is scrubbed (src/diagnostics/scrub.ts); the user sees the full message.
    recordError('plugin', new Error(`Plugin ${manifest.id} ${manifest.version} stopped (${kind}): ${message}`), { handled: true })
    if (this.runtimes.get(key)?.runtime.manifest === manifest) this.notify(`The plugin "${manifest.name}" was stopped. ${message} Reload it from Developer › Plugins.`, 'error')
    if (this.panel?.key === key) this.panel = { ...this.panel, busy: false, error: `The plugin stopped: ${message}` }
    this.bump()
  }

  /** Registers every running plugin's functions (and removes gone ones) on both engines. True when anything changed. */
  private async syncFunctions(): Promise<boolean> {
    const descriptions = optional<IDescriptionService>(this.deps.injector, IDescriptionService)
    let changed = false
    const owners = new Set<string>()
    for (const [key, { runtime }] of this.runtimes) {
      const owner = ownerOf(key)
      owners.add(owner)
      const functions = runtime.state === 'running' || runtime.state === 'stopped' ? runtime.functions : []
      const wanted = JSON.stringify(functions.map((f) => f.name))
      if (this.asked.get(owner) === wanted && this.registered.has(owner)) continue
      this.asked.set(owner, wanted)
      const local = defineScriptFunctions(this.deps.univerAPI, functions, descriptions ? (info) => descriptions.registerDescriptions([describePluginFunction(info, runtime.manifest)]) : undefined, owner)
      const remote = this.bridge ? await this.bridge.define(functions.filter((f) => !local.clashes.includes(f.name)), owner) : local
      const clashes = [...new Set([...local.clashes, ...remote.clashes])]
      this.clashes.set(key, clashes)
      this.registered.set(owner, JSON.stringify(local.names))
      changed = true
    }
    for (const owner of [...this.registered.keys()]) {
      if (owners.has(owner)) continue
      defineScriptFunctions(this.deps.univerAPI, [], undefined, owner)
      if (this.bridge) await this.bridge.define([], owner)
      setScriptFunctionCaller(null, owner)
      this.registered.delete(owner)
      this.asked.delete(owner)
      this.clashes.delete(owner.slice('plugin:'.length))
      changed = true
    }
    return changed
  }

  /** Univer commands, ribbon buttons (and so palette entries) for every running or stopped plugin with the ui permission. */
  private syncCommands(): void {
    const commands = optional<ICommandService>(this.deps.injector, ICommandService)
    const menus = this.deps.ui?.menus ?? null
    const icons = this.deps.ui?.icons ?? null
    const buttonType = this.deps.ui?.buttonType ?? 0
    const active = new Map<string, PluginManifest>()
    for (const [key, { runtime }] of this.runtimes) if (runtime.manifest.permissions.includes('ui')) active.set(key, runtime.manifest)

    // Univer commands.
    for (const [key, disposables] of [...this.commandDisposables]) {
      if (active.has(key)) continue
      disposables.forEach((d) => d.dispose())
      this.commandDisposables.delete(key)
    }
    if (commands) {
      for (const [key, manifest] of active) {
        if (this.commandDisposables.has(key)) continue
        const list: IDisposable[] = []
        for (const command of manifest.contributes.commands) {
          list.push(commands.registerCommand({ id: commandIdOf(manifest.id, command.id), type: CommandType.COMMAND, handler: () => this.runCommandFromUi(key, command.id) }))
        }
        for (const panel of manifest.contributes.panels) {
          list.push(commands.registerCommand({ id: panelCommandIdOf(manifest.id, panel.id), type: CommandType.COMMAND, handler: () => this.openPanelFromUi(key, panel.id) }))
        }
        this.commandDisposables.set(key, list)
      }
    }

    // Ribbon groups: one per plugin and tab; panels go with the Plugins tab group.
    const groups: Array<DynamicRibbonGroup & { items: Array<{ id: string; title: string; tooltip: string; icon: string }> }> = []
    for (const [key, manifest] of active) {
      const byTab = new Map<string, typeof groups[number]>()
      const group = (tab: string) => {
        let g = byTab.get(tab)
        if (!g) {
          const tabKey = RIBBON_TAB_KEYS[tab] ?? RIBBON_TAB_KEYS.Plugins
          g = { key: `plugins.group.${safeKey(key)}.${safeKey(tab)}`, tab: tabKey, caption: `Plugins: ${manifest.name}`, buttons: [], items: [] }
          byTab.set(tab, g)
          groups.push(g)
        }
        return g
      }
      for (const command of manifest.contributes.commands) {
        const id = commandIdOf(manifest.id, command.id)
        let icon = 'plugin-default-icon'
        if (command.icon && icons) {
          icon = `plugin-icon-${safeKey(manifest.id)}-${safeKey(command.id)}-${shortHash(command.icon)}`
          if (!this.iconKeys.has(icon)) {
            this.iconKeys.add(icon)
            this.disposables.push(icons.register(icon, iconComponent(command.icon)))
          }
        }
        const g = group(command.tab)
        g.buttons.push({ id, shortName: command.shortName })
        g.items.push({ id, title: command.title, tooltip: command.tooltip, icon })
      }
      for (const panel of manifest.contributes.panels) {
        const id = panelCommandIdOf(manifest.id, panel.id)
        const g = group('Plugins')
        const shortName = panel.title.length > 20 ? `${panel.title.slice(0, 19)}…` : panel.title
        g.buttons.push({ id, shortName })
        g.items.push({ id, title: panel.title, tooltip: `Open the ${manifest.name} panel "${panel.title}"`, icon: 'plugin-panel-icon' })
      }
    }
    if (icons && !this.iconKeys.has('plugin-panel-icon')) {
      this.iconKeys.add('plugin-panel-icon')
      this.disposables.push(icons.register('plugin-panel-icon', iconComponent('M2.5 2.5h11v11h-11z M9.5 2.5v11')))
    }
    setDynamicRibbonGroups('plugins', groups.map(({ items: _items, ...g }) => g))

    if (menus) {
      const next = new Map(groups.map((g, i) => [g.key, JSON.stringify([g.tab, i, g.caption, g.items])]))
      const ribbon: Record<string, Record<string, unknown>> = {}
      const tabNode = (tab: string) => {
        if (!ribbon[tab]) ribbon[tab] = tab === RIBBON_TAB_KEYS.Plugins ? { order: PLUGINS_TAB_ORDER, title: 'Plugins' } : {}
        return ribbon[tab]
      }
      let touched = false
      // Gone or changed groups are replaced by an empty node (Univer leaves out groups with nothing in them).
      for (const [key, signature] of this.menuGroups) {
        if (next.get(key) === signature) continue
        const tab = JSON.parse(signature)[0] as string
        tabNode(tab)[key] = { replace: true }
        touched = true
      }
      groups.forEach((g, i) => {
        if (this.menuGroups.get(g.key) === next.get(g.key)) return
        const node: Record<string, unknown> = { replace: true, order: 100 + i, title: g.caption }
        g.items.forEach((item, j) => {
          node[item.id] = { order: j, menuItemFactory: () => ({ id: item.id, type: buttonType, title: item.title, tooltip: item.tooltip, icon: item.icon }) }
        })
        tabNode(g.tab)[g.key] = node
        touched = true
      })
      this.menuGroups = next
      if (touched) menus.mergeMenu({ ribbon })
    }
  }

  private runCommandFromUi(key: string, commandId: string): boolean {
    const runtime = this.runtime(key)
    const entry = this.entry(key)
    if (!runtime || !entry) return false
    if (runtime.state === 'stopped') {
      this.notify(`The plugin "${entry.manifest.name}" is stopped${runtime.error ? `: ${runtime.error}` : ''}. Reload it from Developer › Plugins.`, 'warning')
      return false
    }
    void this.runCommand(key, commandId)
    return true
  }

  private openPanelFromUi(key: string, panelId: string): boolean {
    const runtime = this.runtime(key)
    if (!runtime) return false
    void this.openPanel(key, panelId)
    return true
  }

  private showBars(unitId: string | null, waiting: PluginManifest[]): void {
    if (unitId && waiting.length && !this.trust.wasDismissed(unitId, waiting) && unitId === this.unitId()) {
      const names = waiting.map((m) => `${m.name} (${permissionWords(m)})`).join('; ')
      showNotice({
        key: NOTICE,
        message: `This workbook (${describeProvenance(provenanceOf(unitId))}) contains ${waiting.length === 1 ? 'a plugin' : `${waiting.length} plugins`}: ${names}. ${waiting.length === 1 ? 'It stays' : 'They stay'} off until you enable ${waiting.length === 1 ? 'it' : 'them'}. Enable only if you trust where it came from.`,
        enableLabel: 'Enable plugins',
        onEnable: () => this.approveWorkbook(unitId),
        onLater: () => this.trust.dismiss(unitId, waiting),
      })
    } else if (!waiting.length) hideNotice(NOTICE)

    // Network: asked once per session per plugin version, never granted by default.
    const ask = [...this.runtimes.entries()].map(([key, r]) => ({ key, manifest: r.runtime.manifest })).filter(({ manifest }) => {
      const hash = this.hashes.get(manifest.source)
      return manifest.permissions.includes('network') && hash && !this.grants.allowed(networkKey(manifest, hash)) && !this.networkAsked.has(networkKey(manifest, hash))
    })
    const first = ask[0]
    if (first) {
      const k = networkKey(first.manifest, this.hashes.get(first.manifest.source)!)
      this.networkAsked.add(k)
      showNotice({
        key: NETWORK_NOTICE,
        message: `The plugin "${first.manifest.name}" asks to use the internet (send and receive data from websites). It runs without it until you allow it, for this session.`,
        enableLabel: 'Allow for this session',
        onEnable: () => void this.setNetwork(first.key, true, false),
      })
    }
  }

  private notify(content: string, type: 'error' | 'warning' | 'info' | 'success'): void {
    try {
      this.deps.univerAPI.showMessage({ content, type: type as never, duration: 6000 })
    } catch {
      // No message service (tests).
    }
  }

  dispose(): void {
    this.disposed = true
    for (const key of [...this.runtimes.keys()]) this.stopRuntime(key)
    for (const owner of this.registered.keys()) {
      defineScriptFunctions(this.deps.univerAPI, [], undefined, owner)
      void this.bridge?.define([], owner)
      setScriptFunctionCaller(null, owner)
    }
    this.registered.clear()
    this.syncCommands()
    setDynamicRibbonGroups('plugins', [])
    this.bridge?.dispose()
    hideNotice(NOTICE)
    hideNotice(NETWORK_NOTICE)
    this.unmount?.()
    this.disposables.forEach((d) => d.dispose())
    this.listeners.clear()
  }
}

function shortHash(text: string): string {
  let h = 5381
  for (let i = 0; i < text.length; i++) h = ((h * 33) ^ text.charCodeAt(i)) >>> 0
  return h.toString(16)
}

/** A 16×16 icon from checked path data (src/plugins/manifest.ts validIconPath), drawn by React as an attribute. */
function iconComponent(d: string) {
  return () => createElement('svg', { viewBox: '0 0 16 16', width: '1em', height: '1em', fill: 'none', stroke: 'currentColor', strokeWidth: 1.2, strokeLinecap: 'round', strokeLinejoin: 'round', 'aria-hidden': true }, createElement('path', { d }))
}

/** Autocomplete help for a plugin function. */
export function describePluginFunction(info: UdfInfo, manifest: PluginManifest) {
  return describe(
    info.name,
    FunctionType.User,
    info.description || `Function from the plugin "${manifest.name}".`,
    info.params.map((p) => [p.name, p.description || p.name, '"text"', p.type === 'any[]' ? 'optional repeat' : p.optional ? 'optional' : undefined] as [string, string, string, ('optional' | 'repeat' | 'optional repeat')?]),
    `${info.description || 'Plugin function.'} From the plugin "${manifest.name}" ${manifest.version} (runs in its sandbox).`,
  )
}

/** The runtime's main export for src/plugins/index.ts. */
export function createPluginManager(deps: PluginManagerDeps): PluginManager {
  return new PluginManager(deps)
}
