/**
 * From a recognised file to an import plan: the raw rows that go into a data table (every
 * value as text, exactly as in the file), and the query steps that clean them, each one a
 * visible, editable step in the Query Editor:
 *
 *   Kept columns → Renamed columns → Cleaned text → Trimmed spaces → Changed type (Date, in
 *   the detected order) → Filtered rows (no date: title, heading and total lines) → Parsed
 *   amount (signed; money in − money out) → Parsed amount (Balance) → Year, Month → Account
 *   → Removed duplicates (Date, Amount, Description, FITID / Balance) → Categorised.
 *
 * Pure.
 */
import { type DecimalMark, inferDecimal } from '../../query/bank-steps'
import { newStepId, type Step, type StepBody } from '../../query/model'
import { type DateOrder, type DateOrderGuess, inferDateOrder } from './dates'
import { type LayoutDetection, presetById, type PresetId, type Role, ROLE_COLUMN, ROLES } from './presets'

/** The name of the sheet table that holds category rules (Univer table names have no spaces). */
export const RULES_TABLE = 'Category_Rules'
export const RULES_SHEET = 'Category Rules'
/** Above this many rows the result goes to a DuckDB data table by default. */
export const BIG_FILE_ROWS = 50_000

export interface ImportChoices {
  preset: PresetId
  columns: Partial<Record<Role, number>>
  dateOrder: DateOrder
  decimal: DecimalMark
  flip: boolean
  /** Account name added as a column when the file has none ('' = none). */
  account: string
  dedupe: boolean
  categorise: boolean
}

/** What the dialog starts with, from the detection. */
export function defaultChoices(detection: LayoutDetection): { choices: ImportChoices; dates: DateOrderGuess } {
  const preset = presetById(detection.preset)
  const column = (role: Role) => {
    const at = detection.columns[role]
    return at === undefined ? [] : detection.rows.slice(0, 2000).map((r) => r[at] ?? '')
  }
  let dates = inferDateOrder(column('date'), preset.dateOrder)
  // A bank's own layout settles values that fit both orders; the generic layout asks.
  if (dates.ambiguous && preset.id !== 'generic' && !/disagree/.test(dates.reason)) {
    dates = { ...dates, order: preset.dateOrder, ambiguous: false, reason: `${dates.reason.replace(/ Choose the format\.$/, '')} ${preset.label} files use ${preset.dateOrder === 'dmy' ? 'day first' : preset.dateOrder === 'mdy' ? 'month first' : 'year first'}.` }
  }
  const amounts = [...column('amount'), ...column('moneyIn'), ...column('moneyOut'), ...column('balance')]
  return {
    choices: {
      preset: preset.id,
      columns: { ...detection.columns },
      dateOrder: dates.order ?? preset.dateOrder,
      decimal: inferDecimal(amounts),
      flip: !!preset.flip,
      account: '',
      dedupe: true,
      categorise: true,
    },
    dates,
  }
}

/** Why the choices cannot make a query, or null. */
export function choicesProblem(c: ImportChoices): string | null {
  if (c.columns.date === undefined) return 'Choose the date column.'
  if (c.columns.amount === undefined && c.columns.moneyIn === undefined && c.columns.moneyOut === undefined) return 'Choose the amount column, or the money in / money out columns.'
  const seen = new Map<number, Role>()
  for (const role of ROLES) {
    const at = c.columns[role]
    if (at === undefined) continue
    if (seen.has(at)) return `One column cannot be both ${seen.get(at)} and ${role}.`
    seen.set(at, role)
  }
  return null
}

const step = (body: StepBody, name?: string): Step => ({ ...body, id: newStepId(), ...(name ? { name } : {}) }) as Step

/**
 * The cleaning steps over a data table with columns `headers`.
 * @param hasRulesTable whether the categorise step can read the rules table
 */
export function importSteps(headers: readonly string[], c: ImportChoices): Step[] {
  const roles = ROLES.filter((r) => c.columns[r] !== undefined && headers[c.columns[r]!] !== undefined)
  // With a signed amount, money in/out columns are not read (and the other way round).
  const useInOut = c.columns.amount === undefined
  const kept = roles.filter((r) => (useInOut ? r !== 'amount' : r !== 'moneyIn' && r !== 'moneyOut'))
  const raw = (r: Role) => headers[c.columns[r]!]
  const steps: Step[] = []
  steps.push(step({ type: 'keepColumns', columns: kept.map(raw) }, 'Kept the statement columns'))
  const renames = kept.filter((r) => raw(r) !== ROLE_COLUMN[r]).map((r) => ({ from: raw(r), to: ROLE_COLUMN[r] }))
  if (renames.length) steps.push(step({ type: 'rename', renames }, 'Renamed columns'))
  const textual = kept.filter((r) => r === 'description' || r === 'memo' || r === 'reference').map((r) => ROLE_COLUMN[r])
  if (textual.length) {
    steps.push(step({ type: 'transform', columns: textual, op: 'clean' }, 'Removed control characters'))
    steps.push(step({ type: 'transform', columns: textual, op: 'collapse' }, 'Trimmed spaces'))
  }
  steps.push(step({ type: 'changeType', changes: [{ column: 'Date', to: 'date' }], locale: { decimal: c.decimal, dateOrder: c.dateOrder } }, `Parsed dates (${c.dateOrder.toUpperCase()})`))
  steps.push(step({ type: 'filter', group: { join: 'and', items: [{ column: 'Date', op: 'notBlank' }] } }, 'Removed rows without a date'))
  if (useInOut) {
    steps.push(step({ type: 'amount', mode: 'inOut', ...(kept.includes('moneyIn') ? { moneyIn: 'Money In' } : {}), ...(kept.includes('moneyOut') ? { moneyOut: 'Money Out' } : {}), decimal: c.decimal, ...(c.flip ? { flip: true } : {}), name: 'Amount' }))
  } else {
    steps.push(step({ type: 'amount', mode: 'single', column: 'Amount', decimal: c.decimal, ...(c.flip ? { flip: true } : {}), name: 'Amount' }))
  }
  if (kept.includes('balance')) steps.push(step({ type: 'amount', mode: 'single', column: 'Balance', decimal: c.decimal, name: 'Balance' }))
  steps.push(step({ type: 'addColumn', name: 'Year', expression: 'YEAR([Date])' }))
  steps.push(step({ type: 'addColumn', name: 'Month', expression: 'MONTH([Date])' }))
  if (!kept.includes('account') && c.account.trim()) {
    steps.push(step({ type: 'addColumn', name: 'Account', expression: `"${c.account.trim().replace(/"/g, '""')}"` }, 'Added the account name'))
  }
  if (c.dedupe) {
    const keys = ['Date', 'Amount', 'Description', ...(kept.includes('fitid') ? ['FITID'] : []), ...(kept.includes('balance') ? ['Balance'] : [])].filter((k) => k !== 'Description' || kept.includes('description'))
    steps.push(step({ type: 'removeDuplicates', columns: keys }, `Removed duplicates (${keys.join(', ')})`))
  }
  if (c.categorise && kept.includes('description')) {
    steps.push(step({ type: 'categorise', column: 'Description', amountColumn: 'Amount', name: 'Category', rulesTable: RULES_TABLE }))
  }
  return steps
}

/** The raw rows for the data table: the header plus the data rows, every value text. */
export function rawRows(detection: LayoutDetection): string[][] {
  return [detection.headers, ...detection.rows.map((r) => detection.headers.map((_, i) => String(r[i] ?? '')))]
}

/** A query name for an import: the account, else the preset, else the file. */
export function importName(fileName: string, choices: ImportChoices): string {
  if (choices.account.trim()) return `Bank – ${choices.account.trim()}`.slice(0, 120)
  const preset = presetById(choices.preset)
  const base = fileName.replace(/\.[^.]+$/, '').trim()
  return (preset.id === 'generic' || preset.id === 'ofx' ? `Bank – ${base || 'Statement'}` : `Bank – ${preset.label.replace(/ \(.*\)$/, '')}`).slice(0, 120)
}
