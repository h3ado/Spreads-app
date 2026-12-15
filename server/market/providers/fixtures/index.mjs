// @ts-check
/**
 * Canned provider answers, shaped like each service's documented JSON (values made up), and a
 * stand-in `fetch` that serves them: tests run every adapter without the network
 * (tests/market/providers.test.ts). Nothing here is used by the app.
 *
 *   const { fetch, calls } = fixtureFetch(FMP_ROUTES)
 *   const provider = createProvider({ apiKey: 'test-key', env: {}, fetch })
 *
 * A route gets the request URL and headers and returns `{ status?, body }` (body: any JSON value
 * or a string sent as is), `'hang'` (never answers: a timeout), or undefined (404).
 */

/** @typedef {{ status?: number, body: unknown, headers?: Record<string, string> } | 'hang' | undefined} Reply */
/** @typedef {(url: URL, headers: Record<string, string>) => Reply} Route */

/**
 * @param {Route} route
 * @returns {{ fetch: import('../../provider.mjs').ProviderFetch, calls: Array<{ url: string, headers: Record<string, string> }> }}
 */
export function fixtureFetch(route) {
  /** @type {Array<{ url: string, headers: Record<string, string> }>} */
  const calls = []
  /** @type {import('../../provider.mjs').ProviderFetch} */
  const fetch = async (url, init) => {
    calls.push({ url, headers: { ...init.headers } })
    const reply = route(new URL(url), init.headers)
    if (reply === 'hang') {
      return new Promise((_, reject) => init.signal.addEventListener('abort', () => reject(init.signal.reason), { once: true }))
    }
    const status = reply?.status ?? (reply ? 200 : 404)
    const body = reply === undefined ? { message: 'not found' } : reply.body
    return new Response(typeof body === 'string' ? body : JSON.stringify(body), { status, headers: { 'content-type': 'application/json', ...reply?.headers } })
  }
  return { fetch, calls }
}

// ---------------------------------------------------------------------------
// Financial Modeling Prep (stable API)
// ---------------------------------------------------------------------------

export const FMP = {
  quoteMSFT: [{
    symbol: 'MSFT', name: 'Microsoft Corporation', price: 415.5, changePercentage: 1.2, change: 4.93, volume: 21000000, dayLow: 409.1, dayHigh: 417.2,
    yearHigh: 468.35, yearLow: 366.5, marketCap: 3088000000000, priceAvg50: 420.1, priceAvg200: 410.3, exchange: 'NASDAQ', open: 410.2, previousClose: 410.57,
    timestamp: 1733000000, extraFieldIgnored: { nested: true },
  }],
  quoteEURUSD: [{ symbol: 'EURUSD', name: 'EUR/USD', price: 1.0832, change: 0.001, changePercentage: 0.09, timestamp: 1733000000, exchange: 'FOREX' }],
  profileMSFT: [{ symbol: 'MSFT', companyName: 'Microsoft Corporation', currency: 'USD', exchange: 'NASDAQ', exchangeFullName: 'NASDAQ Global Select', price: 415.5, marketCap: 3088000000000 }],
  historyMSFT: [
    { symbol: 'MSFT', date: '2024-01-12', open: 385.49, high: 388.68, low: 384.65, close: 388.47, volume: 21661100, change: 2.98, changePercent: 0.77, vwap: 387.2 },
    { symbol: 'MSFT', date: '2024-01-11', open: 386, high: 390.68, low: 380.38, close: 384.63, volume: 27850800 },
    { symbol: 'MSFT', date: '2024-01-10', open: 376.37, high: 384.17, low: 376.32, close: 382.77, volume: 25514200 },
    { symbol: 'MSFT', date: '2024-01-09', open: 372.01, high: 375.99, low: 371.19, close: 375.79, volume: 20830000 },
    { symbol: 'MSFT', date: '2024-01-08', open: 369.3, high: 375.2, low: 369.01, close: 374.69, volume: 23134000 },
    { symbol: 'MSFT', date: 'not a date', open: 1, high: 1, low: 1, close: 1, volume: 1 },
    { symbol: 'MSFT', date: '2024-01-05', open: 'NaN', high: 372, low: 366, close: 367.75, volume: 20987000 },
  ],
  historyEURUSD: [
    { symbol: 'EURUSD', date: '2024-06-28', open: 1.0703, high: 1.0762, low: 1.0698, close: 1.0705, volume: 0 },
    { symbol: 'EURUSD', date: '2024-06-27', open: 1.0713, high: 1.0722, low: 1.0687, close: 1.0702, volume: 0 },
  ],
  incomeAnnual: [
    { date: '2024-06-30', symbol: 'MSFT', reportedCurrency: 'USD', fiscalYear: '2024', period: 'FY', revenue: 245122000000, grossProfit: 171008000000, ebitda: 133009000000, operatingIncome: 109433000000, netIncome: 88136000000, eps: 11.86, epsDiluted: 11.8, weightedAverageShsOut: 7431000000, weightedAverageShsOutDil: 7469000000 },
    { date: '2023-06-30', symbol: 'MSFT', reportedCurrency: 'USD', fiscalYear: '2023', period: 'FY', revenue: 211915000000, grossProfit: 146052000000, ebitda: 105140000000, operatingIncome: 88523000000, netIncome: 72361000000, eps: 9.72, epsDiluted: 9.68, weightedAverageShsOutDil: 7472000000 },
  ],
  incomeQuarter: [
    { date: '2024-09-30', fiscalYear: '2025', period: 'Q1', reportedCurrency: 'USD', revenue: 65585000000, netIncome: 24667000000, epsDiluted: 3.3 },
    { date: '2024-06-30', fiscalYear: '2024', period: 'Q4', reportedCurrency: 'USD', revenue: 64727000000, netIncome: 22036000000, epsDiluted: 2.95 },
    { date: '2024-03-31', fiscalYear: '2024', period: 'Q3', reportedCurrency: 'USD', revenue: 61858000000, netIncome: 21939000000, epsDiluted: 2.94 },
    { date: '2023-12-31', fiscalYear: '2024', period: 'Q2', reportedCurrency: 'USD', revenue: 62020000000, netIncome: 21870000000, epsDiluted: 2.93 },
  ],
  balanceAnnual: [
    { date: '2024-06-30', fiscalYear: '2024', period: 'FY', reportedCurrency: 'USD', totalAssets: 512163000000, totalDebt: 97852000000, cashAndCashEquivalents: 18315000000 },
  ],
  cashFlowAnnual: [
    { date: '2024-06-30', fiscalYear: '2024', period: 'FY', reportedCurrency: 'USD', operatingCashFlow: 118548000000, capitalExpenditure: -44477000000, freeCashFlow: 74071000000 },
  ],
  keyMetricsAnnual: [
    { date: '2024-06-30', fiscalYear: '2024', period: 'FY', reportedCurrency: 'USD', marketCap: 3322000000000, enterpriseValue: 3401000000000, evToEBITDA: 25.57 },
  ],
  ratiosAnnual: [{ date: '2024-06-30', fiscalYear: '2024', period: 'FY', priceToEarningsRatio: 37.69 }],
  keyMetricsTtm: [{ symbol: 'MSFT', marketCap: 3088000000000, enterpriseValueTTM: 3150000000000, evToEBITDATTM: 22.4 }],
  ratiosTtm: [{ symbol: 'MSFT', priceToEarningsRatioTTM: 34.9 }],
  searchName: [
    { symbol: 'MSFT', name: 'Microsoft Corporation', currency: 'USD', exchangeFullName: 'NASDAQ Global Select', exchange: 'NASDAQ' },
    { symbol: 'MSF.DE', name: 'Microsoft Corporation', currency: 'EUR', exchange: 'XETRA' },
    { symbol: 'bad symbol!', name: 'Dropped' },
  ],
  limitReached: { 'Error Message': 'Limit Reach . Please upgrade your plan or visit our documentation for more details' },
}

/** @type {Route} */
export const FMP_ROUTES = (url) => {
  if (url.hostname !== 'financialmodelingprep.com') return undefined
  const q = url.searchParams
  const symbol = q.get('symbol')
  const period = q.get('period')
  switch (url.pathname) {
    case '/stable/quote': return symbol === 'MSFT' || symbol === 'AAPL' ? { body: FMP.quoteMSFT } : symbol === 'EURUSD' ? { body: FMP.quoteEURUSD } : { body: [] }
    case '/stable/profile': return symbol === 'MSFT' ? { body: FMP.profileMSFT } : { body: [] }
    case '/stable/historical-price-eod/full': return symbol === 'MSFT' ? { body: FMP.historyMSFT } : symbol === 'EURUSD' ? { body: FMP.historyEURUSD } : { body: [] }
    case '/stable/income-statement': return { body: period === 'quarter' ? FMP.incomeQuarter : FMP.incomeAnnual }
    case '/stable/balance-sheet-statement': return { body: period === 'quarter' ? [] : FMP.balanceAnnual }
    case '/stable/cash-flow-statement': return { body: period === 'quarter' ? [] : FMP.cashFlowAnnual }
    case '/stable/key-metrics': return { body: FMP.keyMetricsAnnual }
    case '/stable/ratios': return { body: FMP.ratiosAnnual }
    case '/stable/key-metrics-ttm': return { body: FMP.keyMetricsTtm }
    case '/stable/ratios-ttm': return { body: FMP.ratiosTtm }
    case '/stable/search-name':
    case '/stable/search-symbol': return { body: FMP.searchName }
    default: return undefined
  }
}

// ---------------------------------------------------------------------------
// Alpha Vantage
// ---------------------------------------------------------------------------

/** @param {Array<[string, number, number, number, number, number]>} rows */
const avSeries = (rows) => Object.fromEntries(rows.map(([date, o, h, l, c, v]) => [date, { '1. open': String(o), '2. high': String(h), '3. low': String(l), '4. close': String(c), '5. volume': String(v) }]))

export const ALPHA_VANTAGE = {
  globalQuote: {
    'Global Quote': {
      '01. symbol': 'IBM', '02. open': '168.70', '03. high': '170.11', '04. low': '168.01', '05. price': '169.68', '06. volume': '3954780',
      '07. latest trading day': '2024-06-28', '08. previous close': '168.92', '09. change': '0.76', '10. change percent': '0.4499%',
    },
  },
  daily: {
    'Meta Data': { '1. Information': 'Daily Prices (open, high, low, close) and Volumes', '2. Symbol': 'IBM' },
    'Time Series (Daily)': avSeries([
      ['2024-06-28', 168.7, 170.11, 168.01, 169.68, 3954780],
      ['2024-06-27', 167.88, 169.4, 167.5, 168.92, 3101200],
      ['2024-06-26', 166.6, 168.2, 165.9, 167.9, 2900000],
      ['2024-06-24', 170.2, 171.0, 168.0, 170.4, 4100000],
    ]),
  },
  monthly: {
    'Meta Data': { '2. Symbol': 'IBM' },
    'Monthly Time Series': avSeries([
      ['2024-06-28', 166.5, 178.46, 163.53, 172.95, 80000000],
      ['2024-05-31', 167.5, 172.0, 160.0, 166.85, 75000000],
      ['2024-04-30', 190.0, 196.9, 165.0, 166.2, 90000000],
    ]),
  },
  fxLatest: {
    'Realtime Currency Exchange Rate': {
      '1. From_Currency Code': 'USD', '2. From_Currency Name': 'United States Dollar', '3. To_Currency Code': 'JPY', '4. To_Currency Name': 'Japanese Yen',
      '5. Exchange Rate': '160.86000000', '6. Last Refreshed': '2024-06-28 21:55:01', '7. Time Zone': 'UTC', '8. Bid Price': '160.85', '9. Ask Price': '160.87',
    },
  },
  fxDaily: {
    'Meta Data': { '2. From Symbol': 'EUR', '3. To Symbol': 'USD' },
    'Time Series FX (Daily)': {
      '2024-06-28': { '1. open': '1.0703', '2. high': '1.0762', '3. low': '1.0698', '4. close': '1.0713' },
      '2024-06-27': { '1. open': '1.0702', '2. high': '1.0722', '3. low': '1.0687', '4. close': '1.0703' },
    },
  },
  overview: {
    Symbol: 'IBM', AssetType: 'Common Stock', Name: 'International Business Machines', Exchange: 'NYSE', Currency: 'USD', Country: 'USA',
    LatestQuarter: '2024-06-30', MarketCapitalization: '156000000000', EBITDA: '14600000000', PERatio: '19.1', TrailingPE: '19.1', EPS: '8.86',
    '52WeekHigh': '199.18', '52WeekLow': '135.87', EVToEBITDA: '13.3', SharesOutstanding: '921000000', ForwardPE: 'None',
  },
  search: {
    bestMatches: [
      { '1. symbol': 'IBM', '2. name': 'International Business Machines Corp', '3. type': 'Equity', '4. region': 'United States', '8. currency': 'USD', '9. matchScore': '1.0000' },
      { '1. symbol': 'IBM.LON', '2. name': 'International Business Machines Corp', '3. type': 'Equity', '4. region': 'United Kingdom', '8. currency': 'GBX', '9. matchScore': '0.8000' },
    ],
  },
  income: {
    symbol: 'IBM',
    annualReports: [
      { fiscalDateEnding: '2023-12-31', reportedCurrency: 'USD', grossProfit: '34300000000', totalRevenue: '61860000000', operatingIncome: '10300000000', ebitda: '14600000000', netIncome: '7502000000' },
      { fiscalDateEnding: '2022-12-31', reportedCurrency: 'USD', grossProfit: '32687000000', totalRevenue: '60530000000', operatingIncome: '8900000000', ebitda: 'None', netIncome: '1639000000' },
    ],
    quarterlyReports: [
      { fiscalDateEnding: '2024-03-31', reportedCurrency: 'USD', totalRevenue: '14462000000', netIncome: '1575000000', operatingIncome: '1500000000' },
      { fiscalDateEnding: '2023-12-31', reportedCurrency: 'USD', totalRevenue: '17381000000', netIncome: '3288000000', operatingIncome: '3600000000' },
      { fiscalDateEnding: '2023-09-30', reportedCurrency: 'USD', totalRevenue: '14752000000', netIncome: '1704000000', operatingIncome: '2000000000' },
      { fiscalDateEnding: '2023-06-30', reportedCurrency: 'USD', totalRevenue: '15475000000', netIncome: '1583000000', operatingIncome: '2100000000' },
    ],
  },
  balance: {
    symbol: 'IBM',
    annualReports: [{ fiscalDateEnding: '2023-12-31', reportedCurrency: 'USD', totalAssets: '135241000000', cashAndCashEquivalentsAtCarryingValue: '13068000000', shortLongTermDebtTotal: '56548000000', commonStockSharesOutstanding: '916000000' }],
    quarterlyReports: [{ fiscalDateEnding: '2024-03-31', reportedCurrency: 'USD', totalAssets: '137167000000', cashAndCashEquivalentsAtCarryingValue: '14600000000', shortTermDebt: '6000000000', longTermDebt: '50000000000', commonStockSharesOutstanding: '919000000' }],
  },
  cashFlow: {
    symbol: 'IBM',
    annualReports: [{ fiscalDateEnding: '2023-12-31', reportedCurrency: 'USD', operatingCashflow: '13931000000', capitalExpenditures: '1245000000' }],
    quarterlyReports: [],
  },
  earnings: {
    symbol: 'IBM',
    annualEarnings: [{ fiscalDateEnding: '2023-12-31', reportedEPS: '9.62' }, { fiscalDateEnding: '2022-12-31', reportedEPS: '9.13' }],
    quarterlyEarnings: [{ fiscalDateEnding: '2024-03-31', reportedDate: '2024-04-24', reportedEPS: '1.68', estimatedEPS: '1.6' }],
  },
  note: { Note: 'Thank you for using Alpha Vantage! Our standard API call frequency is 5 calls per minute and 25 calls per day.' },
  information: { Information: 'We have detected your API key as TEST-KEY-123 and our standard API rate limit is 25 requests per day.' },
  premium: { Information: 'Thank you for using Alpha Vantage! This is a premium endpoint. You may subscribe to any of the premium plans.' },
  errorMessage: { 'Error Message': 'Invalid API call. Please retry or visit the documentation (https://www.alphavantage.co/documentation/) for TIME_SERIES_DAILY.' },
}

/** @type {Route} */
export const ALPHA_VANTAGE_ROUTES = (url) => {
  if (url.hostname !== 'www.alphavantage.co' || url.pathname !== '/query') return undefined
  const q = url.searchParams
  const symbol = q.get('symbol')
  if (symbol && symbol.includes('INVALID')) return { body: ALPHA_VANTAGE.errorMessage }
  switch (q.get('function')) {
    case 'GLOBAL_QUOTE': return { body: symbol === 'IBM' ? ALPHA_VANTAGE.globalQuote : { 'Global Quote': {} } }
    case 'TIME_SERIES_DAILY': return { body: ALPHA_VANTAGE.daily }
    case 'TIME_SERIES_MONTHLY': return { body: ALPHA_VANTAGE.monthly }
    case 'CURRENCY_EXCHANGE_RATE': return { body: ALPHA_VANTAGE.fxLatest }
    case 'FX_DAILY': return { body: ALPHA_VANTAGE.fxDaily }
    case 'OVERVIEW': return { body: symbol === 'IBM' ? ALPHA_VANTAGE.overview : {} }
    case 'SYMBOL_SEARCH': return { body: ALPHA_VANTAGE.search }
    case 'INCOME_STATEMENT': return { body: ALPHA_VANTAGE.income }
    case 'BALANCE_SHEET': return { body: ALPHA_VANTAGE.balance }
    case 'CASH_FLOW': return { body: ALPHA_VANTAGE.cashFlow }
    case 'EARNINGS': return { body: ALPHA_VANTAGE.earnings }
    default: return { body: ALPHA_VANTAGE.errorMessage }
  }
}

// ---------------------------------------------------------------------------
// Polygon
// ---------------------------------------------------------------------------

/** Midnight New York time (05:00 UTC in winter, 04:00 in summer) as Polygon stamps daily bars. @param {string} date */
const nyMidnight = (date) => Date.parse(`${date}T00:00:00-05:00`) - (/-0[4-9]-|-10-/.test(date) ? 3600_000 : 0)

export const POLYGON = {
  aggsMSFT: {
    ticker: 'MSFT', queryCount: 3, resultsCount: 3, adjusted: true, status: 'OK', request_id: 'r1',
    results: [
      { v: 23134000, vw: 373.1, o: 369.3, c: 374.69, h: 375.2, l: 369.01, t: nyMidnight('2024-01-08'), n: 300000 },
      { v: 20830000, vw: 374.2, o: 372.01, c: 375.79, h: 375.99, l: 371.19, t: nyMidnight('2024-01-09'), n: 280000 },
      { v: 25514200, vw: 380.9, o: 376.37, c: 382.77, h: 384.17, l: 376.32, t: nyMidnight('2024-01-10'), n: 310000 },
      { v: 'x', o: null, c: 1, h: 1, l: 1, t: nyMidnight('2024-01-11') },
    ],
  },
  details: {
    status: 'OK', request_id: 'r2',
    results: { ticker: 'MSFT', name: 'Microsoft Corp', market: 'stocks', locale: 'us', primary_exchange: 'XNAS', type: 'CS', active: true, currency_name: 'usd', market_cap: 3088000000000 },
  },
  prevEURUSD: { ticker: 'C:EURUSD', status: 'OK', results: [{ T: 'C:EURUSD', v: 1, o: 1.07, c: 1.0715, h: 1.072, l: 1.069, t: Date.parse('2024-06-28T00:00:00Z') + 4 * 3600_000 }] },
  search: {
    status: 'OK',
    results: [
      { ticker: 'MSFT', name: 'Microsoft Corp', market: 'stocks', primary_exchange: 'XNAS', active: true },
      { ticker: 'MSFU', name: 'Direxion Daily MSFT Bull 2X Shares', market: 'stocks', primary_exchange: 'BATS', active: true },
    ],
  },
  financials: {
    status: 'OK',
    results: [
      {
        start_date: '2023-07-01', end_date: '2024-06-30', fiscal_period: 'FY', fiscal_year: '2024', timeframe: 'annual',
        financials: {
          income_statement: {
            revenues: { value: 245122000000, unit: 'USD', label: 'Revenues', order: 100 },
            gross_profit: { value: 171008000000, unit: 'USD', label: 'Gross Profit', order: 800 },
            net_income_loss_attributable_to_parent: { value: 88136000000, unit: 'USD', label: 'Net Income/Loss Attributable To Parent', order: 3500 },
            diluted_earnings_per_share: { value: 11.8, unit: 'USD / shares', label: 'Diluted Earnings Per Share', order: 4300 },
          },
          balance_sheet: { assets: { value: 512163000000, unit: 'USD', label: 'Assets', order: 100 } },
          cash_flow_statement: { net_cash_flow_from_operating_activities: { value: 118548000000, unit: 'USD' } },
        },
      },
      {
        start_date: '2022-07-01', end_date: '2023-06-30', fiscal_period: 'FY', fiscal_year: '2023', timeframe: 'annual',
        financials: { income_statement: { revenues: { value: 211915000000, unit: 'USD' } } },
      },
    ],
  },
  notAuthorized: { status: 'NOT_AUTHORIZED', request_id: 'r3', message: 'You are not entitled to this data. Please upgrade your plan at https://polygon.io/pricing' },
}

/** @type {Route} */
export const POLYGON_ROUTES = (url) => {
  if (url.hostname !== 'api.polygon.io') return undefined
  const path = decodeURIComponent(url.pathname)
  if (path.startsWith('/v2/aggs/ticker/MSFT/range/1/day/')) return { body: POLYGON.aggsMSFT }
  if (path === '/v2/aggs/ticker/AAPL/prev') return { body: { status: 'OK', results: [{ c: 1, o: 1, h: 1, l: 1, t: 0 }] } }
  if (path === '/v2/aggs/ticker/C:EURUSD/prev') return { body: POLYGON.prevEURUSD }
  if (path === '/v3/reference/tickers/MSFT') return { body: POLYGON.details }
  if (path === '/v3/reference/tickers') return { body: POLYGON.search }
  if (path === '/vX/reference/financials') return url.searchParams.get('timeframe') === 'quarterly' ? { status: 403, body: POLYGON.notAuthorized } : { body: POLYGON.financials }
  return undefined
}

// ---------------------------------------------------------------------------
// Frankfurter
// ---------------------------------------------------------------------------

/** @type {Route} */
export const FRANKFURTER_ROUTES = (url) => {
  if (url.hostname !== 'api.frankfurter.dev') return undefined
  const base = url.searchParams.get('base')
  const to = url.searchParams.get('symbols') ?? ''
  if (base === 'XXX' || to === 'XXX') return { status: 404, body: { message: 'not found' } }
  const day = url.pathname.replace('/v1/', '')
  if (day === 'latest') return { body: { amount: 1, base, date: '2024-12-13', rates: { [to]: base === 'EUR' ? 1.0505 : 0.9519 } } }
  // Weekends answer with the Friday before; before 1999 with the first fixing.
  const answered = day === '2024-06-29' || day === '2024-06-30' ? '2024-06-28' : day < '1999-01-04' ? '1999-01-04' : day
  return { body: { amount: 1, base, date: answered, rates: { [to]: base === 'EUR' ? 1.0705 : 0.9341 } } }
}
