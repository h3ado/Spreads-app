/**
 * Rolling forecast: the pure part. A model on a timeline has Actual periods (through the timeline's
 * `actualsThrough`) and Forecast periods. Rolling forward one period takes the closing period's
 * actuals, writes them over that period's forecast cells, keeps what was forecast (value and
 * formula) in a hidden "Forecast archive" sheet, moves the timeline's A/F split, and optionally adds
 * one period at the end so the forecast horizon keeps its length.
 *
 * State lives in the `SHEET_FIN_ROLLING_PLUGIN` resource (src/util/keyed-resource.ts), changed only
 * by `finance.rolling.mutation.set` (keyed `finance.` in src/collab/ot/keyed.ts), one item per
 * timeline: `timeline:<id>` → settings and the log of rolls. The archive itself is cells.
 *
 * Pure: no engine, no DOM.
 */
export const ROLLING_RESOURCE = 'SHEET_FIN_ROLLING_PLUGIN' as const
export const SET_ROLLING_MUTATION = 'finance.rolling.mutation.set'
export const ARCHIVE_SHEET = 'Forecast archive'
export const REPORT_SHEET = 'Forecast vs Actual'
/** Future periods captured at each roll ("what was forecast when"). */
export const VINTAGE_PERIODS = 12
/** Rolls kept in the log. */
export const MAX_ROLLS = 240

export interface RollRecord {
  n: number
  at: number
  /** Zero-based period that became Actual. */
  period: number
  periodEnd: string
  lines: number
  /** Cells whose forecast was replaced by an actual. */
  replaced: number
  /** A period was added at the end. */
  extended: boolean
  source: string
}

export interface RollingSettings {
  timelineId: string
  /** Keep this many forecast periods (a period is added at the end of each roll); null = do not extend. */
  keepForecast: number | null
  archiveSheetId?: string
  reportSheetId?: string
  /** Next free row of the archive table. */
  archiveNext?: number
  rolls: RollRecord[]
}

const isObject = (value: unknown): value is Record<string, unknown> => typeof value === 'object' && value !== null && !Array.isArray(value)
const DATE = /^\d{4}-\d{2}-\d{2}$/
const int = (value: unknown, max: number): number | null => (Number.isInteger(value) && (value as number) >= 0 && (value as number) <= max ? (value as number) : null)
const text = (value: unknown, max = 200) => (typeof value === 'string' ? value.replace(/[\u0000-\u001F\u007F‪-‮⁦-⁩]/g, '').slice(0, max) : '')

function readRoll(raw: unknown): RollRecord | null {
  if (!isObject(raw)) return null
  const n = int(raw.n, 100_000)
  const period = int(raw.period, 600)
  const at = typeof raw.at === 'number' && Number.isFinite(raw.at) ? raw.at : null
  if (n === null || period === null || at === null || typeof raw.periodEnd !== 'string' || !DATE.test(raw.periodEnd)) return null
  return { n, at, period, periodEnd: raw.periodEnd, lines: int(raw.lines, 1e6) ?? 0, replaced: int(raw.replaced, 1e7) ?? 0, extended: raw.extended === true, source: text(raw.source) }
}

export function readSettings(raw: unknown, key: string): RollingSettings | null {
  if (!isObject(raw) || !key.startsWith('timeline:')) return null
  const timelineId = key.slice(9)
  if (!/^[A-Za-z0-9_-]{1,64}$/.test(timelineId)) return null
  const keep = raw.keepForecast === null ? null : int(raw.keepForecast, 600)
  const out: RollingSettings = {
    timelineId,
    keepForecast: keep && keep > 0 ? keep : null,
    rolls: (Array.isArray(raw.rolls) ? raw.rolls : []).slice(-MAX_ROLLS).map(readRoll).filter((r): r is RollRecord => !!r),
  }
  for (const k of ['archiveSheetId', 'reportSheetId'] as const) {
    const v = text(raw[k], 100)
    if (v) out[k] = v
  }
  const next = int(raw.archiveNext, 1_048_575)
  if (next !== null) out.archiveNext = next
  return out
}

// ------------------------------------------------------------------ the archive table

export const ARCHIVE_HEADERS = ['Roll', 'Closed period', 'Captured', 'Sheet', 'Line', 'Period #', 'Period end', 'Lead', 'Forecast', 'Original formula', 'Actual'] as const
export const ARCHIVE_COL = { roll: 0, closed: 1, captured: 2, sheet: 3, line: 4, period: 5, end: 6, lead: 7, forecast: 8, formula: 9, actual: 10 } as const
/** Header row of the archive; data starts the row below. */
export const ARCHIVE_HEADER_ROW = 2

export interface ArchiveRow {
  roll: number
  closed: string
  captured: string
  sheet: string
  line: string
  /** 1-based period number on the timeline. */
  period: number
  end: string
  /** 1 = the forecast for the period just closed (one period ahead), 2 = two ahead… */
  lead: number
  forecast: number | null
  formula: string
  /** Lead 1: a formula pointing at the model cell (actuals follow later corrections). */
  actualRef?: string
}

// ------------------------------------------------------------------ accuracy

export interface AccuracyPoint {
  line: string
  sheet: string
  period: number
  end: string
  forecast: number | null
  forecastAsOf: string
  first: number | null
  firstAsOf: string
  /** Archive rows (0-based sheet rows) of the forecast and the first forecast. */
  forecastRow: number
  firstRow: number
}

/** Pairs each closed period's one-ahead forecast with the earliest forecast captured for it, line by line. */
export function accuracyPoints(rows: ReadonlyArray<ArchiveRow & { sheetRow: number }>): AccuracyPoint[] {
  const byKey = new Map<string, Array<ArchiveRow & { sheetRow: number }>>()
  for (const row of rows) {
    const key = `${row.sheet}\u0000${row.line}\u0000${row.period}`
    byKey.set(key, [...(byKey.get(key) ?? []), row])
  }
  const out: AccuracyPoint[] = []
  for (const list of byKey.values()) {
    const final = list.filter((r) => r.lead === 1).sort((a, b) => b.roll - a.roll)[0]
    if (!final) continue
    const first = [...list].sort((a, b) => a.roll - b.roll || b.lead - a.lead)[0]
    out.push({
      line: final.line,
      sheet: final.sheet,
      period: final.period,
      end: final.end,
      forecast: final.forecast,
      forecastAsOf: final.captured,
      first: first.forecast,
      firstAsOf: first.captured,
      forecastRow: final.sheetRow,
      firstRow: first.sheetRow,
    })
  }
  return out
}

/** Absolute percentage error; null when the actual is 0 (undefined) or a value is missing. */
export function ape(actual: number | null, forecast: number | null): number | null {
  if (actual === null || forecast === null || actual === 0) return null
  return Math.abs(actual - forecast) / Math.abs(actual)
}

/** Mean absolute percentage error over the points that have one; null when none do. */
export function mape(points: ReadonlyArray<{ actual: number | null; forecast: number | null }>): number | null {
  const errors = points.map((p) => ape(p.actual, p.forecast)).filter((e): e is number => e !== null)
  return errors.length ? errors.reduce((a, b) => a + b, 0) / errors.length : null
}

// ------------------------------------------------------------------ growth drivers

export interface GrowthPattern {
  /** The driver reference as written: `E$5`, `$B$3`, `Growth`, `Assumptions!E5`. */
  driver: string
  kind: 'ref' | 'name'
}

const REF = String.raw`(?:(?:'(?:[^']|'')+'|[A-Za-z_][A-Za-z0-9_.]*)!)?\$?[A-Za-z]{1,3}\$?\d+`
const NAME = String.raw`[A-Za-z_\\][A-Za-z0-9_.]*`

/**
 * A forecast formula that grows the line's previous period by a rate: `=D12*(1+E5)`,
 * `=(1+Growth)*D12`, `=D12*(1+$B$3)`. `previous` is the A1 of the cell to the left (same row).
 */
export function growthPattern(formula: string, previous: string): GrowthPattern | null {
  const f = formula.replace(/('(?:[^']|'')*')|\s+/g, (_m, quoted: string | undefined) => quoted ?? '').replace(/^=/, '')
  if (f.length > 300) return null
  const prev = previous.replace(/\$/g, '').toUpperCase()
  const driver = `(${REF}|${NAME})`
  const shapes = [new RegExp(`^(${REF})\\*\\(1\\+${driver}\\)$`, 'i'), new RegExp(`^\\(1\\+${driver}\\)\\*(${REF})$`, 'i')]
  for (const [i, shape] of shapes.entries()) {
    const m = shape.exec(f)
    if (!m) continue
    const [base, rate] = i === 0 ? [m[1], m[2]] : [m[2], m[1]]
    if (base.replace(/\$/g, '').toUpperCase() !== prev) continue
    const kind = new RegExp(`^${REF}$`, 'i').test(rate) ? 'ref' : 'name'
    if (kind === 'name' && /^(TRUE|FALSE)$/i.test(rate)) return null
    return { driver: rate, kind }
  }
  return null
}

/**
 * Growth per period over the last `n` actual periods: compound `(a[k] / a[k−n])^(1/n) − 1` when
 * both ends are positive, else the mean of the period-on-period changes (skipping zero bases).
 * Null with fewer than n + 1 actual values.
 */
export function trailingGrowth(actuals: ReadonlyArray<number | null>, n: number): number | null {
  const values = actuals.filter((v): v is number => typeof v === 'number' && Number.isFinite(v))
  if (n < 1 || values.length < n + 1) return null
  const tail = values.slice(-(n + 1))
  const first = tail[0]
  const last = tail[tail.length - 1]
  if (first > 0 && last > 0) return (last / first) ** (1 / n) - 1
  const changes: number[] = []
  for (let i = 1; i < tail.length; i++) if (tail[i - 1] !== 0) changes.push(tail[i] / tail[i - 1] - 1)
  return changes.length ? changes.reduce((a, b) => a + b, 0) / changes.length : null
}

/**
 * Pasted actuals, one line each: a label and a number separated by a tab, `;` or the last comma
 * (`Revenue<TAB>1,100`, `COGS; (450)`, `Opex,310`). Parentheses and a leading minus are negative;
 * thousands separators and currency signs are ignored. Lines without a number are skipped.
 */
export function parsePastedActuals(text: string): Array<{ label: string; value: number }> {
  const out: Array<{ label: string; value: number }> = []
  for (const raw of text.split(/\r?\n/).slice(0, 20_000)) {
    const line = raw.trim()
    if (!line) continue
    const m = /^(.*?)[\t;]\s*([^\t;]+)$/.exec(line) ?? /^(.*?)\s{2,}(\S+)$/.exec(line) ?? /^(.*),\s*([-(]?[$€£¥]?\s*[\d.]+\)?%?)$/.exec(line)
    if (!m) continue
    const label = m[1].trim().replace(/^"|"$/g, '')
    let token = m[2].trim().replace(/[$€£¥\s]/g, '')
    const negative = /^\(.*\)$/.test(token) || token.startsWith('-')
    token = token.replace(/[()-]/g, '').replace(/,(?=\d{3}(\D|$))/g, '')
    const value = Number(token)
    if (!label || !token || !Number.isFinite(value)) continue
    out.push({ label: label.slice(0, 200), value: negative ? -value : value })
  }
  return out
}
