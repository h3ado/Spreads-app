// @ts-check
/**
 * Made-up SEC EDGAR answers shaped like the real ones (company_tickers.json and the XBRL
 * companyfacts API), for tests (tests/finance/edgar.test.ts) and the development stand-in
 * (server/edgar/fake.mjs). Every company and number here is fictional.
 *
 *   const { fetch, calls } = fixtureFetch(EDGAR_ROUTES)
 *   const client = createEdgarClient({ userAgent: 'Tests/1.0 tests@tests.invalid', fetch })
 *
 * - WIDGETS (CIK 42, "WIDG"): US GAAP, fiscal years ending the last Saturday of September (FY2023
 *   has 53 weeks); revenue switches from `SalesRevenueNet` to
 *   `RevenueFromContractWithCustomerExcludingAssessedTax` (FY2022 restated from 1,000 to 1,010);
 *   cost of revenue for FY2022 restated in the next 10-K; a 10-K/A restating FY2024 tax and net
 *   income; no GrossProfit, R&D or Liabilities concepts; 10-Qs with three-month income lines
 *   and year-to-date cash flows (Q4 is derived); cover-page shares outstanding (dei).
 * - EUROCORP (CIK 77, "EURC"): IFRS (`ifrs-full`) in EUR, 20-F filings, owners' equity plus
 *   non-controlling interests.
 * - A few broken facts in WIDGETS (a text value, a bad date, a bad accession) that must be
 *   dropped, and an extra unknown concept and field that must be ignored.
 */

export { fixtureFetch } from '../../market/providers/fixtures/index.mjs'

/** @typedef {{ accn: string, form: string, fy: number, fp: string, filed: string }} Filing */

const M = 1_000_000

/** Units by kind of concept. */
const SHARE_CONCEPTS = /^(WeightedAverageNumber|EntityCommonStockSharesOutstanding|AdjustedWeightedAverageShares|WeightedAverageShares)/
const PER_SHARE = /EarningsPerShare|EarningsLossPerShare/

/**
 * Collects facts the way companyfacts groups them: taxonomy → concept → units → facts.
 * @param {string} currency
 */
export function factsBuilder(currency) {
  /** @type {Record<string, Record<string, { label: string, description: string, units: Record<string, unknown[]> }>>} */
  const facts = {}
  /** @param {string} id @param {Filing} filing @param {Record<string, unknown>} period @param {number} val */
  const add = (id, filing, period, val) => {
    const [taxonomy, concept] = id.split(':')
    const unit = SHARE_CONCEPTS.test(concept) ? 'shares' : PER_SHARE.test(concept) ? `${currency}/shares` : currency
    facts[taxonomy] ??= {}
    facts[taxonomy][concept] ??= { label: concept.replace(/([a-z])([A-Z])/g, '$1 $2'), description: `Fictional description of ${concept}.`, units: {} }
    const list = (facts[taxonomy][concept].units[unit] ??= [])
    list.push({ ...period, val, accn: filing.accn, fy: filing.fy, fp: filing.fp, form: filing.form, filed: filing.filed })
  }
  return {
    facts,
    /** @param {Filing} filing @param {string} id @param {string} start @param {string} end @param {number} val */
    duration(filing, id, start, end, val) {
      add(id, filing, { start, end }, val)
    },
    /** @param {Filing} filing @param {string} id @param {string} end @param {number} val */
    instant(filing, id, end, val) {
      add(id, filing, { end }, val)
    },
  }
}

// ---------------------------------------------------------------------------
// WIDGETS: US GAAP, September year ends
// ---------------------------------------------------------------------------

/** @param {string} accn @param {string} form @param {number} fy @param {string} fp @param {string} filed @returns {Filing} */
const filing = (accn, form, fy, fp, filed) => ({ accn, form, fy, fp, filed })

export const WIDGETS_PERIODS = {
  FY2021: { start: '2020-09-27', end: '2021-09-25' },
  FY2022: { start: '2021-09-26', end: '2022-09-24' },
  FY2023: { start: '2022-09-25', end: '2023-09-30' },
  FY2024: { start: '2023-10-01', end: '2024-09-28' },
  // Quarters of FY2023 and FY2024 (Q4s are never reported on their own).
  Q1_2023: { start: '2022-09-25', end: '2022-12-31' },
  Q2_2023: { start: '2023-01-01', end: '2023-04-01' },
  Q3_2023: { start: '2023-04-02', end: '2023-07-01' },
  Q1_2024: { start: '2023-10-01', end: '2023-12-30' },
  Q2_2024: { start: '2023-12-31', end: '2024-03-30' },
  Q3_2024: { start: '2024-03-31', end: '2024-06-29' },
}

export const WIDGETS_FILINGS = {
  K22: filing('0000000042-22-000010', '10-K', 2022, 'FY', '2022-11-04'),
  K23: filing('0000000042-23-000012', '10-K', 2023, 'FY', '2023-11-03'),
  K24: filing('0000000042-24-000011', '10-K', 2024, 'FY', '2024-11-01'),
  K24A: filing('0000000042-25-000001', '10-K/A', 2024, 'FY', '2025-01-15'),
  Q1_24: filing('0000000042-24-000002', '10-Q', 2024, 'Q1', '2024-02-02'),
  Q2_24: filing('0000000042-24-000005', '10-Q', 2024, 'Q2', '2024-05-03'),
  Q3_24: filing('0000000042-24-000008', '10-Q', 2024, 'Q3', '2024-08-02'),
}

/** The annual figures in USD millions, by fiscal year (what the 10-Ks say, before restatements). */
export const WIDGETS_ANNUAL = {
  revenue: { 2021: 900, 2022: 1010, 2023: 1100, 2024: 1200 },
  cogs: { 2021: 540, 2022: 605, 2023: 650, 2024: 700 },
  sga: { 2021: 180, 2022: 200, 2023: 210, 2024: 230 },
  operatingIncome: { 2021: 180, 2022: 205, 2023: 240, 2024: 260 },
  interest: { 2021: 10, 2022: 10, 2023: 12, 2024: 12 },
  pretax: { 2021: 175, 2022: 200, 2023: 230, 2024: 252 },
  tax: { 2021: 35, 2022: 40, 2023: 46, 2024: 52 },
  netIncome: { 2021: 140, 2022: 160, 2023: 184, 2024: 200 },
  epsBasic: { 2021: 1.4, 2022: 1.6, 2023: 1.84, 2024: 2.0 },
  epsDiluted: { 2021: 1.38, 2022: 1.58, 2023: 1.82, 2024: 1.98 },
  sharesDiluted: { 2021: 101.4, 2022: 101.2, 2023: 101.1, 2024: 101.0 },
  cash: { 2021: 100, 2022: 120, 2023: 150, 2024: 180 },
  receivables: { 2021: 150, 2022: 160, 2023: 170, 2024: 190 },
  inventory: { 2021: 80, 2022: 90, 2023: 95, 2024: 100 },
  currentAssets: { 2021: 350, 2022: 390, 2023: 440, 2024: 500 },
  ppe: { 2021: 400, 2022: 420, 2023: 450, 2024: 480 },
  totalAssets: { 2021: 800, 2022: 860, 2023: 950, 2024: 1040 },
  payables: { 2021: 90, 2022: 95, 2023: 100, 2024: 110 },
  currentLiabilities: { 2021: 150, 2022: 160, 2023: 170, 2024: 180 },
  longTermDebt: { 2021: 200, 2022: 200, 2023: 220, 2024: 220 },
  shareCapital: { 2021: 100, 2022: 100, 2023: 100, 2024: 100 },
  retainedEarnings: { 2021: 330, 2022: 380, 2023: 440, 2024: 510 },
  equity: { 2021: 420, 2022: 470, 2023: 530, 2024: 600 },
  liabilitiesAndEquity: { 2021: 800, 2022: 860, 2023: 950, 2024: 1040 },
  da: { 2021: 40, 2022: 45, 2023: 50, 2024: 55 },
  operatingCf: { 2021: 190, 2022: 210, 2023: 240, 2024: 260 },
  capex: { 2021: 60, 2022: 65, 2023: 80, 2024: 85 },
  investingCf: { 2021: -70, 2022: -75, 2023: -90, 2024: -95 },
  dividends: { 2021: 80, 2022: 110, 2023: 124, 2024: 130 },
  financingCf: { 2021: -100, 2022: -115, 2023: -120, 2024: -135 },
}

const WIDGETS_CONCEPT = /** @type {Record<keyof typeof WIDGETS_ANNUAL, string>} */ ({
  revenue: 'us-gaap:RevenueFromContractWithCustomerExcludingAssessedTax',
  cogs: 'us-gaap:CostOfRevenue',
  sga: 'us-gaap:SellingGeneralAndAdministrativeExpense',
  operatingIncome: 'us-gaap:OperatingIncomeLoss',
  interest: 'us-gaap:InterestExpense',
  pretax: 'us-gaap:IncomeLossFromContinuingOperationsBeforeIncomeTaxesExtraordinaryItemsNoncontrollingInterest',
  tax: 'us-gaap:IncomeTaxExpenseBenefit',
  netIncome: 'us-gaap:NetIncomeLoss',
  epsBasic: 'us-gaap:EarningsPerShareBasic',
  epsDiluted: 'us-gaap:EarningsPerShareDiluted',
  sharesDiluted: 'us-gaap:WeightedAverageNumberOfDilutedSharesOutstanding',
  cash: 'us-gaap:CashAndCashEquivalentsAtCarryingValue',
  receivables: 'us-gaap:AccountsReceivableNetCurrent',
  inventory: 'us-gaap:InventoryNet',
  currentAssets: 'us-gaap:AssetsCurrent',
  ppe: 'us-gaap:PropertyPlantAndEquipmentNet',
  totalAssets: 'us-gaap:Assets',
  payables: 'us-gaap:AccountsPayableCurrent',
  currentLiabilities: 'us-gaap:LiabilitiesCurrent',
  longTermDebt: 'us-gaap:LongTermDebtNoncurrent',
  shareCapital: 'us-gaap:CommonStocksIncludingAdditionalPaidInCapital',
  retainedEarnings: 'us-gaap:RetainedEarningsAccumulatedDeficit',
  equity: 'us-gaap:StockholdersEquity',
  liabilitiesAndEquity: 'us-gaap:LiabilitiesAndStockholdersEquity',
  da: 'us-gaap:DepreciationDepletionAndAmortization',
  operatingCf: 'us-gaap:NetCashProvidedByUsedInOperatingActivities',
  capex: 'us-gaap:PaymentsToAcquirePropertyPlantAndEquipment',
  investingCf: 'us-gaap:NetCashProvidedByUsedInInvestingActivities',
  dividends: 'us-gaap:PaymentsOfDividends',
  financingCf: 'us-gaap:NetCashProvidedByUsedInFinancingActivities',
})

const INSTANTS = new Set(['cash', 'receivables', 'inventory', 'currentAssets', 'ppe', 'totalAssets', 'payables', 'currentLiabilities', 'longTermDebt', 'shareCapital', 'retainedEarnings', 'equity', 'liabilitiesAndEquity'])
const scaleOf = (/** @type {string} */ key) => (key.startsWith('eps') ? 1 : M)

/** Quarterly figures (USD millions) the 10-Qs report: three-month income lines, year-to-date cash flows. */
export const WIDGETS_QUARTERS = {
  revenue: { Q1_2023: 260, Q2_2023: 270, Q3_2023: 275, Q1_2024: 280, Q2_2024: 290, Q3_2024: 300 },
  cogs: { Q1_2023: 150, Q2_2023: 155, Q3_2023: 160, Q1_2024: 160, Q2_2024: 170, Q3_2024: 175 },
  netIncome: { Q1_2023: 44, Q2_2023: 45, Q3_2023: 46, Q1_2024: 45, Q2_2024: 47, Q3_2024: 49 },
  epsDiluted: { Q1_2023: 0.43, Q2_2023: 0.44, Q3_2023: 0.45, Q1_2024: 0.45, Q2_2024: 0.47, Q3_2024: 0.49 },
  /** Year to date from the fiscal year's start. */
  operatingCfYtd: { Q1_2023: 55, Q2_2023: 115, Q3_2023: 175, Q1_2024: 60, Q2_2024: 125, Q3_2024: 190 },
  cash: { Q1_2024: 160, Q2_2024: 165, Q3_2024: 170 },
  totalAssets: { Q1_2024: 960, Q2_2024: 980, Q3_2024: 1000 },
}

export function widgetsCompanyFacts() {
  const P = WIDGETS_PERIODS
  const F = WIDGETS_FILINGS
  const b = factsBuilder('USD')
  /** @param {import('./index.mjs').Filing} filing @param {keyof typeof WIDGETS_ANNUAL} key @param {2021 | 2022 | 2023 | 2024} year @param {number} [override] */
  const annual = (filing, key, year, override) => {
    const period = P[/** @type {'FY2021'} */ (`FY${year}`)]
    const val = (override ?? WIDGETS_ANNUAL[key][year]) * scaleOf(key)
    if (INSTANTS.has(key)) b.instant(filing, WIDGETS_CONCEPT[key], period.end, val)
    else b.duration(filing, WIDGETS_CONCEPT[key], period.start, period.end, val)
  }
  const keys = /** @type {Array<keyof typeof WIDGETS_ANNUAL>} */ (Object.keys(WIDGETS_ANNUAL))
  // 10-K FY2022: FY2022, FY2021 (and FY2020 is not part of the fixture). Revenue as SalesRevenueNet.
  for (const key of keys) {
    for (const year of /** @type {const} */ ([2021, 2022])) {
      if (key === 'revenue') {
        b.duration(F.K22, 'us-gaap:SalesRevenueNet', P[`FY${year}`].start, P[`FY${year}`].end, (year === 2022 ? 1000 : 900) * M)
        continue
      }
      // FY2022's cost of revenue as first reported (restated to 605 a year later).
      annual(F.K22, key, year, key === 'cogs' && year === 2022 ? 600 : undefined)
    }
  }
  // 10-K FY2023: FY2023 and FY2022 (income and cash flow lines back to FY2022, balances too).
  for (const key of keys) for (const year of /** @type {const} */ ([2022, 2023])) annual(F.K23, key, year)
  // 10-K FY2024: FY2024 and FY2023, tax and net income as first reported (restated by the 10-K/A).
  for (const key of keys) {
    for (const year of /** @type {const} */ ([2023, 2024])) {
      const first = year === 2024 ? { tax: 50, netIncome: 202, epsBasic: 2.02, retainedEarnings: 512, equity: 602, liabilitiesAndEquity: 1042, totalAssets: 1042, currentAssets: 502 }[/** @type {string} */ (key)] : undefined
      annual(F.K24, key, year, first)
    }
  }
  // 10-K/A for FY2024: restated tax, net income, EPS and the balances they move.
  for (const key of /** @type {const} */ (['tax', 'netIncome', 'epsBasic', 'retainedEarnings', 'equity', 'liabilitiesAndEquity', 'totalAssets', 'currentAssets'])) annual(F.K24A, key, 2024)
  // Cover pages: shares outstanding a few weeks after each year end.
  b.instant(F.K22, 'dei:EntityCommonStockSharesOutstanding', '2022-10-21', 100_000_000)
  b.instant(F.K23, 'dei:EntityCommonStockSharesOutstanding', '2023-10-20', 99_000_000)
  b.instant(F.K24, 'dei:EntityCommonStockSharesOutstanding', '2024-10-18', 98_000_000)

  // 10-Qs of FY2024 with the same quarter of FY2023 as comparatives.
  const tenQ = /** @type {const} */ ([['Q1', F.Q1_24], ['Q2', F.Q2_24], ['Q3', F.Q3_24]])
  for (const [q, filing] of tenQ) {
    for (const year of /** @type {const} */ ([2023, 2024])) {
      const key = /** @type {'Q1_2023'} */ (`${q}_${year}`)
      const period = P[key]
      for (const line of /** @type {const} */ (['revenue', 'cogs', 'netIncome', 'epsDiluted'])) {
        b.duration(filing, WIDGETS_CONCEPT[line], period.start, period.end, WIDGETS_QUARTERS[line][key] * scaleOf(line))
      }
      // Cash flows are year to date in a 10-Q.
      b.duration(filing, WIDGETS_CONCEPT.operatingCf, P[/** @type {'FY2023'} */ (`FY${year}`)].start, period.end, WIDGETS_QUARTERS.operatingCfYtd[key] * M)
    }
    const current = P[/** @type {'Q1_2024'} */ (`${q}_2024`)]
    b.instant(filing, WIDGETS_CONCEPT.cash, current.end, WIDGETS_QUARTERS.cash[/** @type {'Q1_2024'} */ (`${q}_2024`)] * M)
    b.instant(filing, WIDGETS_CONCEPT.totalAssets, current.end, WIDGETS_QUARTERS.totalAssets[/** @type {'Q1_2024'} */ (`${q}_2024`)] * M)
    b.instant(filing, WIDGETS_CONCEPT.cash, P.FY2023.end, 150 * M)
  }

  // Broken facts the server must drop, and extras it must ignore.
  const revenue = /** @type {unknown[]} */ (b.facts['us-gaap'].RevenueFromContractWithCustomerExcludingAssessedTax.units.USD)
  revenue.push({ start: '2023-10-01', end: '2024-09-28', val: '1200000000', accn: F.K24.accn, fy: 2024, fp: 'FY', form: '10-K', filed: '2024-11-01' })
  revenue.push({ start: '2023-10-01', end: '2024-13-28', val: 1, accn: F.K24.accn, fy: 2024, fp: 'FY', form: '10-K', filed: '2024-11-01' })
  revenue.push({ start: '2023-10-01', end: '2024-09-28', val: 1, accn: 'not-an-accession', fy: 2024, fp: 'FY', form: '10-K', filed: '2024-11-01' })
  const first = /** @type {Record<string, unknown>} */ (revenue[0])
  first.extraField = { ignored: true }
  b.facts['us-gaap'].SomethingNotMapped = { label: 'Not mapped', description: '', units: { USD: [{ end: '2024-09-28', val: 5, accn: F.K24.accn, fy: 2024, fp: 'FY', form: '10-K', filed: '2024-11-01' }] } }
  return { cik: 42, entityName: 'Fictional Widgets Inc.', facts: b.facts, unexpected: 'ignored' }
}

// ---------------------------------------------------------------------------
// EUROCORP: IFRS in EUR
// ---------------------------------------------------------------------------

export const EUROCORP_ANNUAL = {
  'ifrs-full:Revenue': { 2023: 5000, 2024: 5400 },
  'ifrs-full:CostOfSales': { 2023: 3000, 2024: 3200 },
  'ifrs-full:GrossProfit': { 2023: 2000, 2024: 2200 },
  'ifrs-full:ProfitLossFromOperatingActivities': { 2023: 800, 2024: 900 },
  'ifrs-full:FinanceCosts': { 2023: 50, 2024: 55 },
  'ifrs-full:ProfitLossBeforeTax': { 2023: 760, 2024: 860 },
  'ifrs-full:IncomeTaxExpenseContinuingOperations': { 2023: 190, 2024: 215 },
  'ifrs-full:ProfitLossAttributableToOwnersOfParent': { 2023: 560, 2024: 635 },
  'ifrs-full:ProfitLoss': { 2023: 570, 2024: 645 },
  'ifrs-full:BasicEarningsLossPerShare': { 2023: 2.8, 2024: 3.18 },
  'ifrs-full:CashAndCashEquivalents': { 2023: 900, 2024: 1000 },
  'ifrs-full:CurrentAssets': { 2023: 3000, 2024: 3300 },
  'ifrs-full:Assets': { 2023: 9000, 2024: 9500 },
  'ifrs-full:CurrentLiabilities': { 2023: 2000, 2024: 2100 },
  'ifrs-full:Liabilities': { 2023: 5000, 2024: 5100 },
  'ifrs-full:EquityAttributableToOwnersOfParent': { 2023: 3900, 2024: 4300 },
  'ifrs-full:Equity': { 2023: 4000, 2024: 4400 },
  'ifrs-full:EquityAndLiabilities': { 2023: 9000, 2024: 9500 },
  'ifrs-full:CashFlowsFromUsedInOperatingActivities': { 2023: 1100, 2024: 1200 },
  'ifrs-full:PurchaseOfPropertyPlantAndEquipmentClassifiedAsInvestingActivities': { 2023: 400, 2024: 450 },
  'ifrs-full:CashFlowsFromUsedInInvestingActivities': { 2023: -500, 2024: -520 },
  'ifrs-full:CashFlowsFromUsedInFinancingActivities': { 2023: -300, 2024: -350 },
}
const EUROCORP_INSTANT = /CashAndCashEquivalents$|CurrentAssets$|:Assets$|CurrentLiabilities$|:Liabilities$|Equity|EquityAndLiabilities$/

export function eurocorpCompanyFacts() {
  const b = factsBuilder('EUR')
  const filings = {
    2023: filing('0000000077-24-000003', '20-F', 2023, 'FY', '2024-04-05'),
    2024: filing('0000000077-25-000004', '20-F', 2024, 'FY', '2025-04-04'),
  }
  for (const [id, values] of Object.entries(EUROCORP_ANNUAL)) {
    for (const [year, value] of Object.entries(values)) {
      const f = filings[/** @type {'2023'} */ (year)]
      const val = value * (/PerShare/.test(id) ? 1 : M)
      if (EUROCORP_INSTANT.test(id) && !/ProfitLoss/.test(id)) b.instant(f, id, `${year}-12-31`, val)
      else b.duration(f, id, `${year}-01-01`, `${year}-12-31`, val)
    }
  }
  return { cik: 77, entityName: 'Fictional Eurocorp SE', facts: b.facts }
}

// ---------------------------------------------------------------------------
// The ticker file and routes
// ---------------------------------------------------------------------------

export const TICKERS = {
  0: { cik_str: 42, ticker: 'WIDG', title: 'Fictional Widgets Inc.' },
  1: { cik_str: 77, ticker: 'EURC', title: 'Fictional Eurocorp SE' },
  2: { cik_str: 43, ticker: 'WIDGW', title: 'Fictional Widgets Inc. Warrants' },
  3: { cik_str: 'x', ticker: 'BAD', title: 'Dropped: bad CIK' },
  4: { cik_str: 44, ticker: 'bad ticker!', title: 'Dropped: bad ticker' },
  5: { cik_str: 45, ticker: 'GADG', title: 'Fictional Gadgets Holdings Corp' },
}

/** @type {import('../../market/providers/fixtures/index.mjs').Route} */
export const EDGAR_ROUTES = (url) => {
  if (url.hostname === 'www.sec.gov' && url.pathname === '/files/company_tickers.json') return { body: TICKERS }
  if (url.hostname !== 'data.sec.gov') return undefined
  if (url.pathname === '/api/xbrl/companyfacts/CIK0000000042.json') return { body: widgetsCompanyFacts() }
  if (url.pathname === '/api/xbrl/companyfacts/CIK0000000077.json') return { body: eurocorpCompanyFacts() }
  return undefined
}
