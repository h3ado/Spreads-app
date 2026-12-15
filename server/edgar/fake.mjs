// @ts-check
/**
 * EDGAR_FAKE=1 (development server only; the e2e server turns it on): a made-up company, "FAKE"
 * (Fake Industries Inc., CIK 999999), served through the real client and its checks by a stand-in
 * `fetch`, so Company Financials (SEC)… can be tried without SEC_USER_AGENT and nothing leaves the
 * machine. Its five fiscal years end on 31 December of the five years before the current one, so
 * a three-statement model built today (actuals: the two years before this one) finds matching
 * periods. The fictional WIDG and EURC companies of the test fixtures are listed too.
 *
 * Figures (USD) are generated to tie: each balance sheet balances, totals are the sum of their
 * lines plus an unreported remainder (so the import shows "Other … (derived)" lines), and each
 * 10-K repeats the previous year as a comparative.
 */
import { EDGAR_ROUTES, factsBuilder, fixtureFetch, TICKERS } from './fixtures/index.mjs'

export const FAKE_CIK = 999999
const M = 1_000_000

/** @param {number} [year] the current year */
export function fakeCompanyFacts(year = new Date().getUTCFullYear()) {
  const b = factsBuilder('USD')
  const first = year - 5
  /** @type {Record<number, Record<string, number>>} */
  const v = {}
  let retained = 300
  for (let i = 0; i < 5; i++) {
    const fy = first + i
    const revenue = Math.round(1000 * 1.08 ** i)
    const cogs = Math.round(revenue * 0.58)
    const sga = Math.round(revenue * 0.16)
    const rnd = Math.round(revenue * 0.06)
    const operatingIncome = revenue - cogs - sga - rnd - 5
    const interest = 12
    const pretax = operatingIncome - interest + 3
    const tax = Math.round(pretax * 0.24)
    const netIncome = pretax - tax
    const dividends = Math.round(netIncome * 0.3)
    retained += netIncome - dividends
    const cash = 150 + 20 * i
    const receivables = Math.round(revenue * 0.12)
    const inventory = Math.round(cogs * 0.15)
    const currentAssets = cash + receivables + inventory + 25
    const ppe = 500 + 30 * i
    const payables = Math.round(cogs * 0.1)
    const currentLiabilities = payables + 60
    const longTermDebt = 300 - 20 * i
    const shareCapital = 200
    const equity = shareCapital + retained - 15
    const otherNonCurrentLiabilities = 40
    const totalLiabilities = currentLiabilities + longTermDebt + otherNonCurrentLiabilities
    const totalAssets = totalLiabilities + equity
    v[fy] = {
      revenue, cogs, grossProfit: revenue - cogs, sga, rnd, operatingIncome, interest, pretax, tax, netIncome,
      cash, receivables, inventory, currentAssets, ppe, totalAssets, payables, currentLiabilities, longTermDebt, totalLiabilities,
      shareCapital, retained, equity, liabilitiesAndEquity: totalAssets,
      da: 50 + 3 * i, operatingCf: netIncome + 50 + 3 * i + 8, capex: 70 + 4 * i, investingCf: -(70 + 4 * i) - 6, dividends, financingCf: -dividends - 20,
      epsBasic: Math.round(netIncome / 100 * 100) / 100, epsDiluted: Math.round(netIncome / 102 * 100) / 100,
    }
  }
  const concept = /** @type {Record<string, string>} */ ({
    revenue: 'us-gaap:Revenues', cogs: 'us-gaap:CostOfRevenue', grossProfit: 'us-gaap:GrossProfit', sga: 'us-gaap:SellingGeneralAndAdministrativeExpense',
    rnd: 'us-gaap:ResearchAndDevelopmentExpense', operatingIncome: 'us-gaap:OperatingIncomeLoss', interest: 'us-gaap:InterestExpense',
    pretax: 'us-gaap:IncomeLossFromContinuingOperationsBeforeIncomeTaxesExtraordinaryItemsNoncontrollingInterest', tax: 'us-gaap:IncomeTaxExpenseBenefit',
    netIncome: 'us-gaap:NetIncomeLoss', epsBasic: 'us-gaap:EarningsPerShareBasic', epsDiluted: 'us-gaap:EarningsPerShareDiluted',
    cash: 'us-gaap:CashAndCashEquivalentsAtCarryingValue', receivables: 'us-gaap:AccountsReceivableNetCurrent', inventory: 'us-gaap:InventoryNet',
    currentAssets: 'us-gaap:AssetsCurrent', ppe: 'us-gaap:PropertyPlantAndEquipmentNet', totalAssets: 'us-gaap:Assets', payables: 'us-gaap:AccountsPayableCurrent',
    currentLiabilities: 'us-gaap:LiabilitiesCurrent', longTermDebt: 'us-gaap:LongTermDebtNoncurrent', totalLiabilities: 'us-gaap:Liabilities',
    shareCapital: 'us-gaap:CommonStocksIncludingAdditionalPaidInCapital', retained: 'us-gaap:RetainedEarningsAccumulatedDeficit', equity: 'us-gaap:StockholdersEquity',
    liabilitiesAndEquity: 'us-gaap:LiabilitiesAndStockholdersEquity', da: 'us-gaap:DepreciationDepletionAndAmortization',
    operatingCf: 'us-gaap:NetCashProvidedByUsedInOperatingActivities', capex: 'us-gaap:PaymentsToAcquirePropertyPlantAndEquipment',
    investingCf: 'us-gaap:NetCashProvidedByUsedInInvestingActivities', dividends: 'us-gaap:PaymentsOfDividends', financingCf: 'us-gaap:NetCashProvidedByUsedInFinancingActivities',
  })
  const instant = new Set(['cash', 'receivables', 'inventory', 'currentAssets', 'ppe', 'totalAssets', 'payables', 'currentLiabilities', 'longTermDebt', 'totalLiabilities', 'shareCapital', 'retained', 'equity', 'liabilitiesAndEquity'])
  for (let i = 0; i < 5; i++) {
    const fy = first + i
    const filing = { accn: `0000999999-${String((fy + 1) % 100).padStart(2, '0')}-000010`, form: '10-K', fy, fp: 'FY', filed: `${fy + 1}-02-20` }
    for (const year of i > 0 ? [fy - 1, fy] : [fy]) {
      for (const [key, value] of Object.entries(v[year])) {
        const val = key.startsWith('eps') ? value : value * M
        if (instant.has(key)) b.instant(filing, concept[key], `${year}-12-31`, val)
        else b.duration(filing, concept[key], `${year}-01-01`, `${year}-12-31`, val)
      }
    }
    b.instant(filing, 'dei:EntityCommonStockSharesOutstanding', `${fy + 1}-02-01`, 100_000_000 - i * 500_000)
  }
  return { cik: FAKE_CIK, entityName: 'Fake Industries Inc.', facts: b.facts }
}

/** The stand-in fetch: the ticker file with FAKE added, FAKE's facts, and the test fixtures' companies. */
export function fakeEdgarFetch() {
  const tickers = { ...TICKERS, 100: { cik_str: FAKE_CIK, ticker: 'FAKE', title: 'Fake Industries Inc.' } }
  return fixtureFetch((url, headers) => {
    if (url.hostname === 'www.sec.gov' && url.pathname === '/files/company_tickers.json') return { body: tickers }
    if (url.hostname === 'data.sec.gov' && url.pathname === `/api/xbrl/companyfacts/CIK${String(FAKE_CIK).padStart(10, '0')}.json`) return { body: fakeCompanyFacts() }
    return EDGAR_ROUTES(url, headers)
  }).fetch
}
