/**
 * The group chart of accounts a consolidation maps entity lines to, how each kind of account is
 * translated, and auto-mapping by label. Pure (no engine): used by the builder, the dialog and
 * tests.
 *
 * Sign convention (the three-statement builder's): P&L income positive and costs negative, so a
 * net income is a plain sum; balance-sheet assets, liabilities and equity all positive. Lines
 * stored the other way round (a trial balance with credits negative) get sign −1 in the mapping.
 */

export type AccountType = 'pl' | 'asset' | 'liability' | 'equity' | 'retained'

export interface GroupAccount {
  id: string
  label: string
  type: AccountType
  /** Written by the eliminations only (entities cannot map to it). */
  eliminationOnly?: boolean
  /** Not mapped: worked out (the currency translation reserve). */
  computed?: boolean
}

/** In statement order. Labels are unique: the sheet's formulas match mapping rows by them. */
export const GROUP_ACCOUNTS: readonly GroupAccount[] = [
  { id: 'revenue', label: 'Revenue', type: 'pl' },
  { id: 'icRevenue', label: 'Intercompany revenue', type: 'pl' },
  { id: 'cogs', label: 'Cost of sales', type: 'pl' },
  { id: 'icCost', label: 'Intercompany cost', type: 'pl' },
  { id: 'opex', label: 'Operating expenses', type: 'pl' },
  { id: 'da', label: 'Depreciation and amortisation', type: 'pl' },
  { id: 'otherPl', label: 'Other income and expense', type: 'pl' },
  { id: 'interest', label: 'Net interest', type: 'pl' },
  { id: 'tax', label: 'Income tax', type: 'pl' },
  { id: 'icDiffPl', label: 'Unreconciled intercompany trading', type: 'pl', eliminationOnly: true },
  // Not "Cash": the integrity check would compare it with a model's cash flow in the same column.
  { id: 'cash', label: 'Cash balances', type: 'asset' },
  { id: 'receivables', label: 'Receivables', type: 'asset' },
  { id: 'icReceivable', label: 'Intercompany receivable', type: 'asset' },
  { id: 'inventory', label: 'Inventory', type: 'asset' },
  { id: 'ppe', label: 'PP&E, net', type: 'asset' },
  { id: 'investment', label: 'Investment in subsidiaries', type: 'asset' },
  { id: 'goodwill', label: 'Goodwill / (bargain purchase)', type: 'asset', eliminationOnly: true },
  { id: 'otherAssets', label: 'Other assets', type: 'asset' },
  { id: 'payables', label: 'Payables', type: 'liability' },
  { id: 'icPayable', label: 'Intercompany payable', type: 'liability' },
  { id: 'debt', label: 'Debt', type: 'liability' },
  { id: 'otherLiabilities', label: 'Other liabilities', type: 'liability' },
  { id: 'icDiffBs', label: 'Unreconciled intercompany balance', type: 'liability', eliminationOnly: true },
  { id: 'shareCapital', label: 'Share capital', type: 'equity' },
  { id: 'otherEquity', label: 'Other equity', type: 'equity' },
  { id: 'retained', label: 'Retained earnings', type: 'retained' },
  { id: 'cta', label: 'Currency translation reserve', type: 'equity', computed: true },
  { id: 'nci', label: 'Non-controlling interests', type: 'equity', eliminationOnly: true },
]

export const ACCOUNT_BY_ID: ReadonlyMap<string, GroupAccount> = new Map(GROUP_ACCOUNTS.map((a) => [a.id, a]))

/** Accounts an entity line can be mapped to. */
export const MAPPABLE_ACCOUNTS: readonly GroupAccount[] = GROUP_ACCOUNTS.filter((a) => !a.eliminationOnly && !a.computed)

/** Balance-sheet side of an account type (P&L: null). */
export const sideOf = (type: AccountType): 'asset' | 'liability' | 'equity' | null =>
  type === 'pl' ? null : type === 'asset' ? 'asset' : type === 'liability' ? 'liability' : 'equity'

/** Rate a line is translated at: P&L average, assets and liabilities closing, share capital and other equity historical; retained earnings roll forward. */
export const rateOf = (type: AccountType): 'average' | 'closing' | 'historical' | 'rollforward' =>
  type === 'pl' ? 'average' : type === 'asset' || type === 'liability' ? 'closing' : type === 'retained' ? 'rollforward' : 'historical'

const IC = /\b(inter-?company|intra-?group|ic|related part(y|ies)|group compan(y|ies))\b|\bdue (from|to) (parent|subsidiar|group)|\bloan (to|from) (parent|sub|group)/i

/** Subtotals, totals and checks: never mapped (the consolidation adds lines up itself). */
const TOTAL = /^(total\b|sub-?total|gross (profit|margin)|ebitda?\b|ebit\b|operating (profit|income)|pre-?tax|profit before|net (income|profit|loss|earnings|change|working capital|debt)|(balance|cash) check|check\b|free cash flow|current assets$|current liabilities$)/i

/** First matching rule wins. */
const RULES: ReadonlyArray<[RegExp, string]> = [
  [/receivable|due from|loan (to|receivable)|debtors?\b/i, 'receivables'],
  [/payable|due to|loan from|creditors?\b|accru/i, 'payables'],
  [/^cash\b|\bbank\b|cash and (cash )?equivalents/i, 'cash'],
  [/inventor|\bstocks?\b/i, 'inventory'],
  [/pp&e|property|plant|equipment|fixed assets|tangible/i, 'ppe'],
  [/investments? in (subsidiar|group|associat)|^investment/i, 'investment'],
  [/prepai|other (current |non-current )?assets|intangible/i, 'otherAssets'],
  [/\bdebt\b|borrowing|\bloans?\b|notes payable|revolver|term loan|bond/i, 'debt'],
  [/provision|deferred|other (current |non-current )?liabilit|lease liabilit/i, 'otherLiabilities'],
  [/share capital|common stock|capital stock|paid-?in|share premium|ordinary shares/i, 'shareCapital'],
  [/retained|accumulated (deficit|earnings|profit)|profit and loss reserve/i, 'retained'],
  [/reserve|other equity|\boci\b|other comprehensive/i, 'otherEquity'],
  [/cost of (goods|sales|revenue)|\bcogs\b|direct costs?/i, 'cogs'],
  [/depreciation|amorti[sz]ation/i, 'da'],
  [/interest/i, 'interest'],
  [/\btax/i, 'tax'],
  [/sg&a|selling|general|administrative|operating (expense|cost)|\bopex\b|r&d|research|marketing|salar|wages|rent\b|overhead/i, 'opex'],
  [/other (income|expense|gains?|loss)|gain|loss|exceptional/i, 'otherPl'],
  [/revenue|sales|turnover|fees? income/i, 'revenue'],
]

/** The intercompany variant of an account (receivable → intercompany receivable…), or the account. */
function intercompany(account: string, label: string): string {
  if (account === 'receivables' || account === 'otherAssets') return 'icReceivable'
  if (account === 'payables' || account === 'debt' || account === 'otherLiabilities') return 'icPayable'
  if (account === 'revenue' || account === 'otherPl' && /income/i.test(label)) return 'icRevenue'
  if (account === 'cogs' || account === 'opex' || account === 'otherPl') return 'icCost'
  return account
}

/** The group account a line's label suggests, or '' (not mapped: totals, checks, unknown labels). */
export function suggestAccount(label: string): string {
  const text = label.trim()
  if (!text || TOTAL.test(text)) return ''
  const found = RULES.find(([pattern]) => pattern.test(text))?.[1] ?? ''
  if (!found) return ''
  if (IC.test(text)) {
    // "Loan to Sub (intercompany)" is a receivable, "Loan from Parent" a payable.
    if (/loan to|due from|receivable/i.test(text)) return 'icReceivable'
    if (/loan from|due to|payable|borrowing/i.test(text)) return 'icPayable'
    return intercompany(found, text)
  }
  return found
}

/** Text a SUMIFS criterion can match as it is (no wildcards, no comparison prefix). */
export const plainCriterion = (text: string): boolean => !/[*?~]/.test(text) && !/^[<>=]/.test(text)
