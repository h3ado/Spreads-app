/**
 * The `SHEET_PLUGINS_PLUGIN` resource's shape and reader, without the engine: the
 * store (store.ts) and the .xlsx part (src/io/xlsx/app-data.ts) both read it.
 */
import { type PluginManifest, validateManifest } from './manifest'

export const PLUGINS_RESOURCE = 'SHEET_PLUGINS_PLUGIN'
/** Plugins one workbook may carry. */
export const MAX_WORKBOOK_PLUGINS = 20

export interface WorkbookPlugin {
  manifest: PluginManifest
  enabled: boolean
}

export interface WorkbookPluginsState {
  version: 1
  plugins: WorkbookPlugin[]
}

export const emptyPlugins = (): WorkbookPluginsState => ({ version: 1, plugins: [] })

/** Reads the resource's value: every manifest re-validated, unknown fields dropped, duplicates removed. */
export function readPlugins(value: unknown): WorkbookPluginsState {
  const out = emptyPlugins()
  const list = value && typeof value === 'object' && Array.isArray((value as { plugins?: unknown }).plugins) ? (value as { plugins: unknown[] }).plugins : []
  for (const entry of list.slice(0, MAX_WORKBOOK_PLUGINS)) {
    if (!entry || typeof entry !== 'object') continue
    const checked = validateManifest((entry as { manifest?: unknown }).manifest)
    if (!checked.ok || out.plugins.some((p) => p.manifest.id === checked.manifest.id)) continue
    out.plugins.push({ manifest: checked.manifest, enabled: (entry as { enabled?: unknown }).enabled !== false })
  }
  return out
}

