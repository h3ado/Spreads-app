// @ts-check
/**
 * The XBRL concepts the SEC EDGAR import reads, by standard statement line, in priority order
 * (the first concept with a value for a period wins, per period: filers switch concepts over the
 * years, e.g. `SalesRevenueNet` until 2018, `RevenueFromContractWithCustomerExcludingAssessedTax`
 * after). Shared by the server (server/edgar/facts.mjs keeps only these concepts of a
 * companyfacts answer) and the pure mapping in the browser (src/finance/edgar/).
 *
 * `kind`: `flow` (a duration: income statement, cash flow), `instant` (a balance at a date),
 * `per-share` (a duration in currency per share, never added up), `shares` (a duration count,
 * never added up), `cover` (an instant on a filing's cover page dated after its period end, such
 * as dei:EntityCommonStockSharesOutstanding).
 *
 * Plain data, no imports: loaded by Node and bundled into the page.
 */

/**
 * @typedef {'flow' | 'instant' | 'per-share' | 'shares' | 'cover'} LineKind
 * @typedef {'is' | 'bs' | 'cf'} StatementKey
 * @typedef {{
 *   key: string,
 *   label: string,
 *   statement: StatementKey,
 *   kind: LineKind,
 *   usGaap: string[],
 *   ifrs: string[],
 *   dei?: string[],
 * }} LineConcepts
 */

/** @type {LineConcepts[]} */
export const LINE_CONCEPTS = [
  // ---------------------------------------------------------------- income statement
  {
    key: 'revenue', label: 'Revenue', statement: 'is', kind: 'flow',
    usGaap: ['Revenues', 'RevenueFromContractWithCustomerExcludingAssessedTax', 'RevenueFromContractWithCustomerIncludingAssessedTax', 'SalesRevenueNet', 'SalesRevenueGoodsNet', 'SalesRevenueServicesNet'],
    ifrs: ['Revenue', 'RevenueFromContractsWithCustomers'],
  },
  {
    key: 'cogs', label: 'Cost of revenue', statement: 'is', kind: 'flow',
    usGaap: ['CostOfRevenue', 'CostOfGoodsAndServicesSold', 'CostOfGoodsSold', 'CostOfServices'],
    ifrs: ['CostOfSales'],
  },
  { key: 'grossProfit', label: 'Gross profit', statement: 'is', kind: 'flow', usGaap: ['GrossProfit'], ifrs: ['GrossProfit'] },
  {
    key: 'sga', label: 'Selling, general and administrative', statement: 'is', kind: 'flow',
    usGaap: ['SellingGeneralAndAdministrativeExpense'],
    ifrs: ['SellingGeneralAndAdministrativeExpense'],
  },
  {
    key: 'rnd', label: 'Research and development', statement: 'is', kind: 'flow',
    usGaap: ['ResearchAndDevelopmentExpense', 'ResearchAndDevelopmentExpenseExcludingAcquiredInProcessCost'],
    ifrs: ['ResearchAndDevelopmentExpense'],
  },
  { key: 'operatingIncome', label: 'Operating income', statement: 'is', kind: 'flow', usGaap: ['OperatingIncomeLoss'], ifrs: ['ProfitLossFromOperatingActivities'] },
  {
    key: 'interest', label: 'Interest expense', statement: 'is', kind: 'flow',
    usGaap: ['InterestExpense', 'InterestExpenseNonoperating', 'InterestExpenseDebt', 'InterestAndDebtExpense'],
    ifrs: ['FinanceCosts', 'InterestExpense'],
  },
  {
    key: 'pretax', label: 'Pre-tax income', statement: 'is', kind: 'flow',
    usGaap: ['IncomeLossFromContinuingOperationsBeforeIncomeTaxesExtraordinaryItemsNoncontrollingInterest', 'IncomeLossFromContinuingOperationsBeforeIncomeTaxesMinorityInterestAndIncomeLossFromEquityMethodInvestments'],
    ifrs: ['ProfitLossBeforeTax'],
  },
  { key: 'tax', label: 'Income tax', statement: 'is', kind: 'flow', usGaap: ['IncomeTaxExpenseBenefit'], ifrs: ['IncomeTaxExpenseContinuingOperations'] },
  {
    key: 'netIncome', label: 'Net income', statement: 'is', kind: 'flow',
    usGaap: ['NetIncomeLoss', 'ProfitLoss', 'NetIncomeLossAvailableToCommonStockholdersBasic'],
    ifrs: ['ProfitLossAttributableToOwnersOfParent', 'ProfitLoss'],
  },
  { key: 'epsBasic', label: 'EPS, basic', statement: 'is', kind: 'per-share', usGaap: ['EarningsPerShareBasic', 'EarningsPerShareBasicAndDiluted'], ifrs: ['BasicEarningsLossPerShare'] },
  { key: 'epsDiluted', label: 'EPS, diluted', statement: 'is', kind: 'per-share', usGaap: ['EarningsPerShareDiluted', 'EarningsPerShareBasicAndDiluted'], ifrs: ['DilutedEarningsLossPerShare'] },
  {
    key: 'sharesDiluted', label: 'Weighted average shares, diluted', statement: 'is', kind: 'shares',
    usGaap: ['WeightedAverageNumberOfDilutedSharesOutstanding', 'WeightedAverageNumberOfShareOutstandingBasicAndDiluted'],
    ifrs: ['AdjustedWeightedAverageShares', 'WeightedAverageShares'],
  },
  {
    key: 'sharesOutstanding', label: 'Shares outstanding', statement: 'is', kind: 'cover',
    usGaap: [], ifrs: [], dei: ['EntityCommonStockSharesOutstanding'],
  },

  // ---------------------------------------------------------------- balance sheet
  { key: 'cash', label: 'Cash and cash equivalents', statement: 'bs', kind: 'instant', usGaap: ['CashAndCashEquivalentsAtCarryingValue', 'Cash'], ifrs: ['CashAndCashEquivalents'] },
  {
    key: 'receivables', label: 'Accounts receivable', statement: 'bs', kind: 'instant',
    usGaap: ['AccountsReceivableNetCurrent', 'ReceivablesNetCurrent'],
    ifrs: ['TradeAndOtherCurrentReceivables', 'CurrentTradeReceivables'],
  },
  { key: 'inventory', label: 'Inventory', statement: 'bs', kind: 'instant', usGaap: ['InventoryNet'], ifrs: ['Inventories'] },
  { key: 'currentAssets', label: 'Total current assets', statement: 'bs', kind: 'instant', usGaap: ['AssetsCurrent'], ifrs: ['CurrentAssets'] },
  {
    key: 'ppe', label: 'PP&E, net', statement: 'bs', kind: 'instant',
    usGaap: ['PropertyPlantAndEquipmentNet', 'PropertyPlantAndEquipmentAndFinanceLeaseRightOfUseAssetAfterAccumulatedDepreciationAndAmortization'],
    ifrs: ['PropertyPlantAndEquipment'],
  },
  { key: 'totalAssets', label: 'Total assets', statement: 'bs', kind: 'instant', usGaap: ['Assets'], ifrs: ['Assets'] },
  {
    key: 'payables', label: 'Accounts payable', statement: 'bs', kind: 'instant',
    usGaap: ['AccountsPayableCurrent', 'AccountsPayableAndAccruedLiabilitiesCurrent'],
    ifrs: ['TradeAndOtherCurrentPayables'],
  },
  { key: 'currentLiabilities', label: 'Total current liabilities', statement: 'bs', kind: 'instant', usGaap: ['LiabilitiesCurrent'], ifrs: ['CurrentLiabilities'] },
  {
    key: 'longTermDebt', label: 'Long-term debt', statement: 'bs', kind: 'instant',
    usGaap: ['LongTermDebtNoncurrent', 'LongTermDebtAndCapitalLeaseObligations', 'LongTermDebt'],
    ifrs: ['NoncurrentPortionOfNoncurrentBorrowings', 'LongtermBorrowings'],
  },
  { key: 'totalLiabilities', label: 'Total liabilities', statement: 'bs', kind: 'instant', usGaap: ['Liabilities'], ifrs: ['Liabilities'] },
  {
    key: 'shareCapital', label: 'Share capital and paid-in capital', statement: 'bs', kind: 'instant',
    usGaap: ['CommonStocksIncludingAdditionalPaidInCapital', 'CommonStockValue'],
    ifrs: ['IssuedCapital'],
  },
  { key: 'retainedEarnings', label: 'Retained earnings', statement: 'bs', kind: 'instant', usGaap: ['RetainedEarningsAccumulatedDeficit'], ifrs: ['RetainedEarnings'] },
  {
    key: 'equity', label: 'Total equity', statement: 'bs', kind: 'instant',
    usGaap: ['StockholdersEquity', 'StockholdersEquityIncludingPortionAttributableToNoncontrollingInterest'],
    ifrs: ['EquityAttributableToOwnersOfParent', 'Equity'],
  },
  { key: 'liabilitiesAndEquity', label: 'Total liabilities and equity', statement: 'bs', kind: 'instant', usGaap: ['LiabilitiesAndStockholdersEquity'], ifrs: ['EquityAndLiabilities'] },

  // ---------------------------------------------------------------- cash flow
  { key: 'cfNetIncome', label: 'Net income', statement: 'cf', kind: 'flow', usGaap: ['ProfitLoss', 'NetIncomeLoss'], ifrs: ['ProfitLoss'] },
  {
    key: 'da', label: 'Depreciation and amortisation', statement: 'cf', kind: 'flow',
    usGaap: ['DepreciationDepletionAndAmortization', 'DepreciationAndAmortization', 'DepreciationAmortizationAndAccretionNet', 'Depreciation'],
    ifrs: ['AdjustmentsForDepreciationAndAmortisationExpense', 'DepreciationAndAmortisationExpense'],
  },
  {
    key: 'operatingCf', label: 'Net cash from operating activities', statement: 'cf', kind: 'flow',
    usGaap: ['NetCashProvidedByUsedInOperatingActivities', 'NetCashProvidedByUsedInOperatingActivitiesContinuingOperations'],
    ifrs: ['CashFlowsFromUsedInOperatingActivities'],
  },
  {
    key: 'capex', label: 'Capital expenditure', statement: 'cf', kind: 'flow',
    usGaap: ['PaymentsToAcquirePropertyPlantAndEquipment', 'PaymentsToAcquireProductiveAssets'],
    ifrs: ['PurchaseOfPropertyPlantAndEquipmentClassifiedAsInvestingActivities', 'PurchaseOfPropertyPlantAndEquipment'],
  },
  {
    key: 'investingCf', label: 'Net cash from investing activities', statement: 'cf', kind: 'flow',
    usGaap: ['NetCashProvidedByUsedInInvestingActivities', 'NetCashProvidedByUsedInInvestingActivitiesContinuingOperations'],
    ifrs: ['CashFlowsFromUsedInInvestingActivities'],
  },
  {
    key: 'dividends', label: 'Dividends paid', statement: 'cf', kind: 'flow',
    usGaap: ['PaymentsOfDividends', 'PaymentsOfDividendsCommonStock'],
    ifrs: ['DividendsPaidClassifiedAsFinancingActivities', 'DividendsPaid'],
  },
  {
    key: 'financingCf', label: 'Net cash from financing activities', statement: 'cf', kind: 'flow',
    usGaap: ['NetCashProvidedByUsedInFinancingActivities', 'NetCashProvidedByUsedInFinancingActivitiesContinuingOperations'],
    ifrs: ['CashFlowsFromUsedInFinancingActivities'],
  },
]

/** Taxonomy prefixes the import reads. */
export const TAXONOMIES = /** @type {const} */ (['us-gaap', 'ifrs-full', 'dei'])

/** Every concept the import reads, as `taxonomy:Concept`. */
export function wantedConcepts() {
  /** @type {Set<string>} */
  const out = new Set()
  for (const line of LINE_CONCEPTS) {
    for (const c of line.usGaap) out.add(`us-gaap:${c}`)
    for (const c of line.ifrs) out.add(`ifrs-full:${c}`)
    for (const c of line.dei ?? []) out.add(`dei:${c}`)
  }
  return out
}
