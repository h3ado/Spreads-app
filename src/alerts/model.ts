/**
 * Alerts: rules that tell the user when a value they care about changes in a way they care
 * about ("Cash goes below 0", "the balance test becomes FALSE").
 *
 * Kept in the `SHEET_ALERTS_PLUGIN` resource (src/util/keyed-resource.ts), one entry per rule
 * id. Names and messages are plain text, capped and stripped of control and bidi characters;
 * they are only ever shown as text. Pure: no engine, no DOM.
 */

export const ALERTS_RESOURCE = 'SHEET_ALERTS_PLUGIN' as const
export const SET_ALERT_MUTATION = 'alerts.mutation.set-rule'

export const MAX_NAME = 80
export const MAX_MESSAGE = 300
export const MAX_COOLDOWN_MINUTES = 7 * 24 * 60

export type AlertTarget =
  /** One cell. It follows inserted, deleted and moved rows, columns and cells; `lost` once the cell was deleted (#REF!). */
  | { kind: 'cell'; sheetId: string; row: number; column: number; lost?: true }
  /** A defined name (its first cell). */
  | { kind: 'name'; name: string }
  /** A spreadsheet test (src/checks): TRUE while it passes. */
  | { kind: 'check'; checkId: string }

export type AlertCondition =
  | { kind: 'becomes'; value: boolean }
  | { kind: 'above'; threshold: number }
  | { kind: 'below'; threshold: number }
  | { kind: 'changes' }
  | { kind: 'error' }

export interface AlertRule {
  id: string
  name: string
  target: AlertTarget
  condition: AlertCondition
  /** Shown with the alert in the app (never in a system notification). */
  message?: string
  /** After firing, stay quiet this many minutes (0 or missing: none). */
  cooldownMinutes?: number
  /** Off rules are kept but not checked. Default on. */
  enabled?: boolean
}

const isObject = (value: unknown): value is Record<string, unknown> => typeof value === 'object' && value !== null && !Array.isArray(value)

/** Plain one-line text: control characters (line breaks included) and bidi overrides removed, trimmed, capped. */
export function cleanText(value: unknown, max: number): string {
  if (typeof value !== 'string') return ''
  // eslint-disable-next-line no-control-regex
  const flat = value.replace(/[\u0000-\u001f\u007f-\u009f‎‏‪-‮⁦-⁩]+/g, ' ').replace(/\s+/g, ' ').trim()
  return [...flat].length > max ? [...flat].slice(0, max - 1).join('') + '…' : flat
}

const ID = /^[A-Za-z0-9_-]{1,64}$/
const NAME = /^[A-Za-z_\\][A-Za-z0-9_.\\]{0,254}$/

function readTarget(raw: unknown): AlertTarget | null {
  if (!isObject(raw)) return null
  if (raw.kind === 'cell') {
    const row = raw.row
    const column = raw.column
    if (typeof raw.sheetId !== 'string' || !raw.sheetId || raw.sheetId.length > 200) return null
    if (!Number.isInteger(row) || !Number.isInteger(column) || (row as number) < 0 || (column as number) < 0 || (row as number) > 10_000_000 || (column as number) > 100_000) return null
    return { kind: 'cell', sheetId: raw.sheetId, row: row as number, column: column as number, ...(raw.lost === true ? { lost: true as const } : {}) }
  }
  if (raw.kind === 'name' && typeof raw.name === 'string' && NAME.test(raw.name)) return { kind: 'name', name: raw.name }
  if (raw.kind === 'check' && typeof raw.checkId === 'string' && raw.checkId && raw.checkId.length <= 200) return { kind: 'check', checkId: raw.checkId }
  return null
}

function readCondition(raw: unknown): AlertCondition | null {
  if (!isObject(raw)) return null
  switch (raw.kind) {
    case 'becomes': return typeof raw.value === 'boolean' ? { kind: 'becomes', value: raw.value } : null
    case 'above':
    case 'below': return typeof raw.threshold === 'number' && Number.isFinite(raw.threshold) ? { kind: raw.kind, threshold: raw.threshold } : null
    case 'changes': return { kind: 'changes' }
    case 'error': return { kind: 'error' }
    default: return null
  }
}

/** A stored rule, cleaned; null when it cannot be used. */
export function readRule(raw: unknown, id?: string): AlertRule | null {
  if (!isObject(raw)) return null
  const ruleId = id ?? raw.id
  if (typeof ruleId !== 'string' || !ID.test(ruleId)) return null
  const target = readTarget(raw.target)
  const condition = readCondition(raw.condition)
  if (!target || !condition) return null
  const rule: AlertRule = { id: ruleId, name: cleanText(raw.name, MAX_NAME) || 'Alert', target, condition }
  const message = cleanText(raw.message, MAX_MESSAGE)
  if (message) rule.message = message
  if (typeof raw.cooldownMinutes === 'number' && Number.isFinite(raw.cooldownMinutes) && raw.cooldownMinutes > 0) rule.cooldownMinutes = Math.min(MAX_COOLDOWN_MINUTES, Math.round(raw.cooldownMinutes))
  if (raw.enabled === false) rule.enabled = false
  return rule
}

export const ruleDefinition = (rule: AlertRule | null): string => (rule ? JSON.stringify(rule) : '')

export function describeCondition(condition: AlertCondition): string {
  switch (condition.kind) {
    case 'becomes': return `becomes ${condition.value ? 'TRUE' : 'FALSE'}`
    case 'above': return `goes above ${condition.threshold}`
    case 'below': return `goes below ${condition.threshold}`
    case 'changes': return 'changes'
    case 'error': return 'is an error'
  }
}

export const newRuleId = (): string => `alert-${Date.now().toString(36)}${Math.random().toString(36).slice(2, 7)}`
