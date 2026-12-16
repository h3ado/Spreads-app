/**
 * Saved snapshots for the audit trail. Pure (WebCrypto for SHA-256, which Node and browsers have).
 *
 * - `fileSha256`: SHA-256 of the native .sheet bytes of a workbook JSON (`encodeNativeJson`, the
 *   same bytes Save and backups write) — the hash a sign-off records for its saved version.
 * - `contentSha256`: SHA-256 of the workbook's *content* — what "superseded" compares. Left out:
 *   the audit trail's own resource (signing must not change what was signed), status-only
 *   resources (alerts, schedules, branches), view settings (zoom, scroll), the sheets the change
 *   report wrote, and the cached results of formula cells (a recalculation of NOW() is not an
 *   edit; the formulas and the inputs are). Keys are sorted, so key order never matters.
 * - `snapshotView`: an integrity view of a snapshot (cells, defined names) for input detection
 *   and key outputs in the change report.
 */
import { MAX_COLUMN } from '../audit/formula/parse'
import { ALERTS_RESOURCE } from '../alerts/model'
import { BRANCHES_RESOURCE } from '../branches/model'
import type { IntegrityCell, IntegrityName, IntegritySheet, IntegrityWorkbook } from '../finance/integrity/types'
import { encodeNativeJson } from '../io'
import { SCHEDULES_RESOURCE } from '../schedule/model'
import type { Snapshot, SnapshotCell } from '../workbook/diff'
import { AUDIT_TRAIL_RESOURCE } from './model'

export const DEFINED_NAMES_RESOURCE = 'SHEET_DEFINED_NAME_PLUGIN'
const STATUS_RESOURCES = new Set<string>([AUDIT_TRAIL_RESOURCE, ALERTS_RESOURCE, SCHEDULES_RESOURCE, BRANCHES_RESOURCE])
const VIEW_KEYS = new Set(['zoomRatio', 'scrollTop', 'scrollLeft', 'selections'])

export async function sha256Hex(data: Uint8Array | string): Promise<string> {
  const bytes = typeof data === 'string' ? new TextEncoder().encode(data) : data
  const digest = await crypto.subtle.digest('SHA-256', bytes as BufferSource)
  return [...new Uint8Array(digest)].map((b) => b.toString(16).padStart(2, '0')).join('')
}

/** SHA-256 of the .sheet file a workbook JSON saves as. */
export const fileSha256 = (workbookJson: string): Promise<string> => sha256Hex(encodeNativeJson(workbookJson))

/** JSON with sorted keys and no undefined values. */
export function canonicalJson(value: unknown): string {
  if (value === null || typeof value !== 'object') return JSON.stringify(value ?? null)
  if (Array.isArray(value)) return `[${value.map((v) => (v === undefined ? 'null' : canonicalJson(v))).join(',')}]`
  const entries = Object.entries(value as Record<string, unknown>).filter(([, v]) => v !== undefined).sort(([a], [b]) => (a < b ? -1 : a > b ? 1 : 0))
  return `{${entries.map(([k, v]) => `${JSON.stringify(k)}:${canonicalJson(v)}`).join(',')}}`
}

type AnySnapshot = Snapshot & Record<string, unknown>

/** The content of a snapshot as canonical JSON (see the file comment for what is left out). */
export function contentJson(snapshot: AnySnapshot, excludeSheets: readonly string[] = []): string {
  const skip = new Set(excludeSheets)
  const sheets: Record<string, unknown> = {}
  for (const [id, sheet] of Object.entries(snapshot.sheets ?? {})) {
    if (!sheet || skip.has(id)) continue
    const copy: Record<string, unknown> = {}
    for (const [key, value] of Object.entries(sheet)) if (!VIEW_KEYS.has(key)) copy[key] = value
    const cells: Record<string, Record<string, unknown>> = {}
    for (const [r, row] of Object.entries(sheet.cellData ?? {})) {
      if (!row) continue
      const out: Record<string, unknown> = {}
      for (const [c, cell] of Object.entries(row)) {
        if (!cell) continue
        const formula = (typeof cell.f === 'string' && cell.f) || (typeof cell.si === 'string' && cell.si)
        if (formula) {
          const { v: _v, t: _t, ...rest } = cell as SnapshotCell & Record<string, unknown>
          void _v
          void _t
          out[c] = rest
        } else out[c] = cell
      }
      if (Object.keys(out).length) cells[r] = out
    }
    copy.cellData = cells
    sheets[id] = copy
  }
  const resources = (snapshot.resources ?? []).filter((r) => r?.name && !STATUS_RESOURCES.has(r.name) && r.data).map((r) => ({ name: r.name, data: r.data }))
  resources.sort((a, b) => (a.name! < b.name! ? -1 : 1))
  return canonicalJson({ sheetOrder: (snapshot.sheetOrder ?? []).filter((id) => !skip.has(id)), sheets, styles: snapshot.styles ?? {}, resources })
}

export const contentSha256 = (snapshot: AnySnapshot, excludeSheets: readonly string[] = []): Promise<string> => sha256Hex(contentJson(snapshot, excludeSheets))

// ------------------------------------------------------------------ integrity view of a snapshot

const CELL_BOOLEAN = 3

function cellOf(raw: SnapshotCell | null | undefined): IntegrityCell | null {
  if (!raw) return null
  const f = typeof raw.f === 'string' && raw.f.startsWith('=') ? raw.f : null
  let v = (raw.v ?? null) as IntegrityCell['v']
  if (v === null && raw.p?.body?.dataStream) v = raw.p.body.dataStream.replace(/\r?\n$/, '')
  if (v === '') v = null
  if (raw.t === CELL_BOOLEAN && v !== null) v = v === 1 || v === true || v === 'TRUE'
  if (typeof v === 'object') v = null
  if (v === null && !f) return null
  return { v, f, fmt: null }
}

/** An integrity view of a saved snapshot (formulas as stored; shared-formula followers have none). */
export function snapshotView(snapshot: Snapshot): IntegrityWorkbook {
  const sheets: IntegritySheet[] = []
  for (const id of snapshot.sheetOrder ?? Object.keys(snapshot.sheets ?? {})) {
    const sheet = snapshot.sheets?.[id]
    if (!sheet) continue
    const map = new Map<number, IntegrityCell>()
    let lastRow = -1
    let lastColumn = -1
    for (const [r, row] of Object.entries(sheet.cellData ?? {})) {
      for (const [c, raw] of Object.entries(row ?? {})) {
        const cell = cellOf(raw)
        if (!cell) continue
        const rr = Number(r)
        const cc = Number(c)
        map.set(rr * (MAX_COLUMN + 1) + cc, cell)
        lastRow = Math.max(lastRow, rr)
        lastColumn = Math.max(lastColumn, cc)
      }
    }
    const keys = [...map.keys()].sort((a, b) => a - b)
    const positions = keys.map((k) => [Math.floor(k / (MAX_COLUMN + 1)), k % (MAX_COLUMN + 1)] as const)
    sheets.push({
      id: sheet.id ?? id,
      name: sheet.name ?? id,
      lastRow,
      lastColumn,
      cell: (row, column) => map.get(row * (MAX_COLUMN + 1) + column) ?? null,
      forEach: (visit) => positions.forEach(([r, c], i) => visit(r, c, map.get(keys[i])!)),
      formulas: positions.filter((_, i) => !!map.get(keys[i])!.f),
    })
  }
  return { sheets, names: definedNames(snapshot), timelines: [], iterative: false, circular: [] }
}

export function definedNames(snapshot: Snapshot): IntegrityName[] {
  const entry = snapshot.resources?.find((r) => r?.name === DEFINED_NAMES_RESOURCE)
  if (!entry?.data) return []
  try {
    const map = JSON.parse(entry.data) as Record<string, { name?: unknown; formulaOrRefString?: unknown }>
    return Object.values(map ?? {}).filter((n) => typeof n?.name === 'string' && typeof n.formulaOrRefString === 'string').map((n) => ({ name: n.name as string, ref: n.formulaOrRefString as string }))
  } catch {
    return []
  }
}
