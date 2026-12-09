/**
 * Chart templates (Excel's "Save as Template" / "Change Chart Type > Templates").
 * A template is a chart spec with everything that ties it to one workbook
 * removed: the id, the source range and further areas, the linked title cell
 * and custom error bar ranges. Templates are a user preference, not workbook
 * data, so they live in the browser's localStorage, and can be written to and
 * read from a JSON file to move them between machines.
 */
import { type ChartSpec, createSpec, migrateSpec } from './model'

export const TEMPLATE_FILE_VERSION = 1
const STORAGE_KEY = 'spreadsheet-app.chart-templates'

export interface ChartTemplate {
  name: string
  createdAt: number
  /** A spec whose source is a placeholder; only the formatting is used. */
  spec: Omit<ChartSpec, 'id' | 'source' | 'extraRanges'>
}

const PLACEHOLDER = { sheetId: '', range: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 } }

/** Strips a spec down to its formatting. */
export function toTemplate(spec: ChartSpec, name: string, now = Date.now()): ChartTemplate {
  const { id: _id, source: _source, extraRanges: _extra, ...rest } = spec
  const series: ChartSpec['series'] = {}
  for (const [key, override] of Object.entries(rest.series)) {
    const kept = { ...override }
    // Workbook-specific: hidden series, renamed series, per-point picks and cell ranges for error bars.
    delete kept.hidden
    delete kept.name
    delete kept.points
    if (kept.errorBars) {
      const strip = (bars: typeof kept.errorBars.x) => (bars && bars.type === 'custom' ? undefined : bars)
      const x = strip(kept.errorBars.x)
      const y = strip(kept.errorBars.y)
      if (x || y) kept.errorBars = { ...(x ? { x } : {}), ...(y ? { y } : {}) }
      else delete kept.errorBars
    }
    if (Object.keys(kept).length) series[key] = kept
  }
  return { name: name.trim() || 'Chart template', createdAt: now, spec: { ...rest, series, titleRef: null, options: { ...rest.options, totals: [], totalLabels: [] } } }
}

/** A chart with a template's formatting and its own data, title text kept when the template has none. */
export function applyTemplate(spec: ChartSpec, template: ChartTemplate): ChartSpec {
  const raw = { ...template.spec, id: spec.id, source: spec.source, extraRanges: spec.extraRanges, version: template.spec.version }
  const migrated = migrateSpec(raw)
  if (!migrated) return spec
  return {
    ...migrated,
    id: spec.id,
    source: spec.source,
    extraRanges: spec.extraRanges,
    orientation: spec.orientation,
    headers: spec.headers,
    categories: spec.categories,
    title: migrated.title ?? spec.title,
    titleRef: spec.titleRef,
    options: { ...migrated.options, totals: spec.options.totals, totalLabels: spec.options.totalLabels },
  }
}

/** Reads templates from stored or imported JSON; anything that is not a usable chart is dropped. */
export function readTemplates(raw: unknown): ChartTemplate[] {
  const list = Array.isArray(raw) ? raw : raw && typeof raw === 'object' && Array.isArray((raw as { templates?: unknown }).templates) ? (raw as { templates: unknown[] }).templates : []
  const out: ChartTemplate[] = []
  for (const item of list) {
    if (!item || typeof item !== 'object') continue
    const { name, createdAt, spec } = item as Record<string, unknown>
    const migrated = migrateSpec({ ...(spec as object), id: '', source: PLACEHOLDER })
    if (!migrated || typeof name !== 'string') continue
    const { id: _id, source: _source, extraRanges: _extra, ...rest } = migrated
    out.push({ name, createdAt: typeof createdAt === 'number' ? createdAt : 0, spec: rest })
  }
  return out
}

export function templatesToJson(templates: ChartTemplate[]): string {
  return JSON.stringify({ kind: 'chart-templates', version: TEMPLATE_FILE_VERSION, templates }, null, 2)
}

export interface TemplateStorage {
  getItem(key: string): string | null
  setItem(key: string, value: string): void
}

function storage(): TemplateStorage | null {
  try {
    return typeof localStorage === 'undefined' ? null : localStorage
  } catch {
    return null
  }
}

export function loadTemplates(store: TemplateStorage | null = storage()): ChartTemplate[] {
  try {
    const text = store?.getItem(STORAGE_KEY)
    return text ? readTemplates(JSON.parse(text)) : []
  } catch {
    return []
  }
}

export function saveTemplates(templates: ChartTemplate[], store: TemplateStorage | null = storage()): void {
  store?.setItem(STORAGE_KEY, JSON.stringify(templates))
}

/** Adds (or replaces, by name) a template and returns the new list. */
export function addTemplate(template: ChartTemplate, store: TemplateStorage | null = storage()): ChartTemplate[] {
  const list = loadTemplates(store).filter((t) => t.name !== template.name)
  list.push(template)
  saveTemplates(list, store)
  return list
}

export function removeTemplate(name: string, store: TemplateStorage | null = storage()): ChartTemplate[] {
  const list = loadTemplates(store).filter((t) => t.name !== name)
  saveTemplates(list, store)
  return list
}

/** A spec for previews of a template (thumbnails) with a placeholder source. */
export function templatePreviewSpec(template: ChartTemplate): ChartSpec {
  return { ...createSpec({ id: 'template', type: template.spec.type, source: PLACEHOLDER }), ...template.spec, id: 'template', source: PLACEHOLDER, extraRanges: [] }
}
