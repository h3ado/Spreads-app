/**
 * Edge-triggered alert evaluation. Pure.
 *
 * Each rule remembers the last value it saw and whether its condition held. It fires when the
 * condition starts to hold (FALSE → TRUE), never again while it keeps holding: "A1 goes above
 * 100" fires at 150, stays quiet at 160, and fires again after the value dropped to 50 and rose
 * to 120. "Changes" fires on every change of value. The first value a rule sees (when the
 * workbook opens, or the rule is created or edited) is the baseline and never fires.
 *
 * A cooldown keeps a rule quiet for N minutes after it fired; an edge inside the cooldown is
 * used up (it does not fire later while the condition simply goes on holding).
 */
import type { AlertCondition, AlertRule } from './model'

export type AlertValue = number | string | boolean | null | { error: string }

export interface RuleState {
  value: AlertValue
  matched: boolean
  lastFiredAt: number | null
}

export interface StepResult {
  state: RuleState
  fire: boolean
  /** The value before this one (for the log). */
  before: AlertValue
  /** It would have fired but was inside the cooldown. */
  suppressed: boolean
}

const isError = (value: AlertValue): value is { error: string } => typeof value === 'object' && value !== null

export function sameValue(a: AlertValue, b: AlertValue): boolean {
  if (isError(a) || isError(b)) return isError(a) && isError(b) && a.error === b.error
  return a === b || (typeof a === 'number' && typeof b === 'number' && Number.isNaN(a) && Number.isNaN(b))
}

/** Whether the condition holds for this value (for "changes": never on its own). */
export function conditionHolds(condition: AlertCondition, value: AlertValue): boolean {
  switch (condition.kind) {
    case 'becomes': return value === condition.value
    case 'above': return typeof value === 'number' && value > condition.threshold
    case 'below': return typeof value === 'number' && value < condition.threshold
    case 'error': return isError(value)
    case 'changes': return false
  }
}

export function step(rule: Pick<AlertRule, 'condition' | 'cooldownMinutes'>, previous: RuleState | undefined, value: AlertValue, now: number): StepResult {
  const matched = conditionHolds(rule.condition, value)
  if (!previous) return { state: { value, matched, lastFiredAt: null }, fire: false, before: null, suppressed: false }
  const edge = rule.condition.kind === 'changes' ? !sameValue(previous.value, value) : matched && !previous.matched
  const cooling = edge && previous.lastFiredAt !== null && !!rule.cooldownMinutes && now - previous.lastFiredAt < rule.cooldownMinutes * 60_000
  const fire = edge && !cooling
  return {
    state: { value, matched, lastFiredAt: fire ? now : previous.lastFiredAt },
    fire,
    before: previous.value,
    suppressed: cooling,
  }
}

/** A value as text for the log and notifications (never formatted beyond this). */
export function valueText(value: AlertValue): string {
  if (value === null) return '(blank)'
  if (isError(value)) return value.error
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE'
  return String(value)
}
