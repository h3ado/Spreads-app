# Market data: STOCKHISTORY, STOCKQUOTE, FXRATE, FXCONVERT and FUNDAMENTAL

The app has five market-data functions:

- `=STOCKHISTORY(stock, start_date, [end_date], [interval], [headers], [property0], ...)` — Excel's function, with Excel's signature: interval 0 daily, 1 weekly, 2 monthly; headers 0 none, 1 a header row (default), 2 the instrument and a header row; properties 0 Date, 1 Close, 2 Open, 3 High, 4 Low, 5 Volume (default Date and Close). It spills one row per period, oldest first. Weekly and monthly rows start with the period that contains `start_date`, so the first date can be earlier than `start_date`. Dates are returned as serial numbers without a format, as in Excel.
- `=STOCKQUOTE(symbol, [field])` — **this app's own function, not Excel's** (Excel uses the Stocks data type). Fields: `price` (default), `change`, `changePercent`, `volume`, `marketCap`, `name`, `currency` (or 0–6 in that order).
- `=FXRATE(from, to, [date])` — **this app's own function** (Excel uses the Currencies data type): how many units of `to` one unit of `from` buys, e.g. `=FXRATE("USD","EUR")` ≈ 0.92. `from`/`to` are three-letter ISO 4217 codes; `date` (a date serial or date text) asks for that day's rate, and a day without one (a weekend, a holiday) gets the last rate before it. Without a date it is the latest rate **at the time it was first fetched**, kept until you refresh. The same currency on both sides is 1 without asking the server.
- `=FXCONVERT(amount, from, to, [date])` — **this app's own function**: `amount × FXRATE(from, to, date)`. Any argument can be a range; the result spills (one value per amount/date), e.g. `=FXCONVERT(B2:B20,"EUR","USD",A2:A20)` converts each dated cash flow at its own day's rate.
- `=FUNDAMENTAL(ticker, field, [period], [fiscal_year])` — **this app's own function**: one figure from a company's statements or market values. Fields: `revenue`, `gross_profit`, `ebitda`, `operating_income`, `net_income`, `eps` (diluted where the provider has it), `shares_out`, `total_assets`, `total_debt`, `cash`, `free_cash_flow`, `market_cap`, `pe`, `ev`, `ev_ebitda` (case, spaces and dashes don't matter; a few aliases such as `"FCF"`, `"Net Income"`, `"EV/EBITDA"`). `period`: `"annual"` (default), `"quarter"` or `"ttm"` (trailing twelve months: the provider's own TTM figure where it has one, otherwise the four newest quarters — flows summed, balances from the newest quarter; four quarters with a gap are refused). `fiscal_year`: the year the fiscal year ends in (the provider's own fiscal year where it reports one); default the newest; not allowed with `"ttm"`. A field the provider lacks is `#N/A`. Market values (`market_cap`, `pe`, `ev`, `ev_ebitda`) are current values with Alpha Vantage, Polygon and the fake provider (a fiscal year gives `#N/A`); Financial Modeling Prep has them per fiscal year. Ranges spill like FXCONVERT. Exported to `.xlsx` as its last value.

Results:

| Situation | Cell |
|---|---|
| Waiting for the server | `#GETTING_DATA` |
| Malformed symbol, currency code, date, option, end before start, range too long; unknown FUNDAMENTAL field or period, a fiscal year with `"ttm"` | `#VALUE!` |
| No provider configured | `#N/A` — selecting the cell (and the first failure of the session) shows "Market data provider not configured — see docs/market-data.md" |
| Unknown symbol or currency, no data in the range, a field the provider lacks, provider error, rate limit, key refused, a provider without exchange rates | `#N/A` with the reason as a message |

## No provider is configured by default

Out of the box the server uses the `none` provider: every request fails with the message above. **The app never contacts a market-data service until you choose one.** Choosing a provider is a decision about licensing and cost, so it is left to you.

## How it works

```
formula worker ──(private MessagePort)──> UI thread ──POST /api/market/history|quote|fx|fundamental──> app server ──> provider
```

- The formula engine runs in a Web Worker and never fetches anything. A new request shows `#GETTING_DATA`; the UI thread (`src/finance/market/host.ts`) answers it and the sheet recalculates.
- Answers are cached per request (function + arguments, e.g. symbol, dates, interval; for FX the pair and the date or "latest") in memory **and in the workbook** (the `SHEET_FINANCE_PLUGIN` resource), so a reopened workbook shows its last values offline, without any request.
- Nothing is refetched on edits or recalculation. **Finance > Refresh Market Data > Refresh All** refreshes every market-data request in the workbook; **Refresh Selected Cells** refreshes the formulas in the selection. A failed refresh keeps the old values.
- `.xlsx` export: STOCKHISTORY is written as `_xlfn.STOCKHISTORY` dynamic-array formula with its cached spilled values (Excel 365 refreshes it); STOCKQUOTE, FXRATE and FXCONVERT are written as their last values, with a line in the export report.

The server route (`server/market-proxy.mjs`) is mounted in the Vite dev server and in `npm run serve`, next to the AI proxy. It:

- accepts only requests from the app's own page (same Host/Origin checks as the AI proxy; the production server binds to 127.0.0.1);
- validates every request (`server/market/validate.mjs`): ticker symbols only (`MSFT`, `XNAS:MSFT`, letters, digits and `. - = ^`), three-letter currency codes (two different ones), ISO dates, interval 0–2, ranges at most 20 years daily / 50 weekly / 100 monthly, small JSON bodies, no extra fields;
- shares identical requests in flight, caches answers (quotes and latest exchange rates 60 s, history and dated rates 10 min, fundamentals 6 h keyed by provider, symbol, field, period and fiscal year) and rate-limits calls that reach the provider (`MARKET_RATE_LIMIT` per minute, default 60; Test connection counts too);
- never passes a provider's raw error text to the browser, only the messages a provider deliberately raises, and runs every message through `scrubSecrets` with `MARKET_API_KEY` (the key, raw and URL-encoded, and anything shaped like `apikey=…` become `[redacted]`).

## Choosing a provider

Settings go in `.env.local` (read by the server only, never bundled into the page; `node scripts/ai-check-dist.mjs` after a build checks that no `MARKET_API_KEY` value — nor an Anthropic key — is in `dist/`):

```
MARKET_PROVIDER=fmp            # fmp | alphavantage | polygon  (default: none)
MARKET_API_KEY=...             # that provider's key
FX_PROVIDER=frankfurter        # optional: exchange rates from the ECB, no key, with any MARKET_PROVIDER
MARKET_RATE_LIMIT=60           # optional: provider calls per minute
```

- **Web app** (`npm run dev`, `npm run serve`): `.env.local` at the project root, next to `package.json`.
- **Desktop app**: `~/Library/Application Support/Spreadsheet/.env.local`. The Electron main process reads it (`electron/server.cjs`, only `ANTHROPIC_*`, `AI_*`, `MARKET_*`, `CONN_*`, `COLLAB_*` and `FX_PROVIDER`) and passes it to the local server's process environment, never to a window; variables set in the shell that started the app win.

Restart the app after changing them. An unknown or broken provider falls back to `none` (or, for `FX_PROVIDER`, to the main provider's own rates) with a console message. **Finance › Market Data…** shows which providers the server uses, whether each is configured, calls and cache hits today, the class of the last error (never its text), a **Test connection** button (one cheap call per configured provider: `POST /api/market/test`) and these instructions. It has no key field, on purpose.

Each provider answers only from its own fixed host over https (`server/market/http.mjs`): an allow-list checked before every request and on every redirect, through the data connections' SSRF-guarded fetch (resolved addresses checked, connection pinned to them, at most 3 redirects), 10 s timeout, 8 MB cap. HTTP 401/402/403 → "not configured" (key refused or not in your plan), 404 → not found, 429 → rate-limited, 5xx and others → provider error; JSON error answers are read the same way. Every field is checked (numbers finite, dates ISO, text trimmed and capped, unknown fields ignored, at most ~21 years of daily bars and 200 statement rows). Nothing provider-specific is retried.

### What to do for each provider

| Provider | `.env.local` | Key | Notes |
|---|---|---|---|
| Financial Modeling Prep | `MARKET_PROVIDER=fmp`, `MARKET_API_KEY=…` | financialmodelingprep.com › Dashboard | Free plan: US tickers, annual statements, 250 calls/day; quarterly statements and TTM-from-quarters need a paid plan (you'll see "not included in your plan"). |
| Alpha Vantage | `MARKET_PROVIDER=alphavantage`, `MARKET_API_KEY=…` | alphavantage.co › Get free API key | Free plan: 25 calls a day, 5 a minute — set `MARKET_RATE_LIMIT=5`. Daily history older than ~100 trading days asks for `outputsize=full`, which may need a premium plan (shown as "needs a premium plan"). |
| Polygon | `MARKET_PROVIDER=polygon`, `MARKET_API_KEY=…` | polygon.io › Dashboard › API Keys | Free plan: 5 calls a minute (`MARKET_RATE_LIMIT=5`), end-of-day data. Polygon now also trades as Massive; the adapter still calls `api.polygon.io`. |
| Frankfurter | `FX_PROVIDER=frankfurter` | none | ECB reference rates (about 30 currencies, working days since 1999-01-04) for FXRATE/FXCONVERT. Combine with any of the above or use alone. |

### Endpoints used

All checked against the providers' public documentation as remembered, **not against live answers** (no key was available when they were written). Fields marked † are the least certain; if a provider answers differently, the cell shows `#N/A` (never a wrong number), and the fix is in one adapter file. The canned answers the tests use are in `server/market/providers/fixtures/index.mjs`.

**Financial Modeling Prep** (`server/market/providers/fmp.mjs`, host `financialmodelingprep.com`, key as `?apikey=`; the "stable" API that new accounts get):

| Use | Endpoint | Fields read |
|---|---|---|
| Quote, profile | `GET /stable/quote?symbol=MSFT` | `price`, `change`, `changePercentage` (older `changesPercentage`), `volume`, `marketCap`, `name`, `exchange`, `open`, `previousClose`, `dayHigh`, `dayLow`, `yearHigh`, `yearLow`, `timestamp` (s), `pe`† (v3 only; else null) |
| Name, currency (cached 1 day) | `GET /stable/profile?symbol=MSFT` | `companyName`, `currency`, `exchange` |
| History, dated FX | `GET /stable/historical-price-eod/full?symbol=MSFT&from=&to=` | array (or older `{ historical: [...] }`) of `date`, `open`, `high`, `low`, `close`, `volume`; weeks/months aggregated here |
| Latest FX | `GET /stable/quote?symbol=EURUSD` | `price`, `timestamp` |
| Search | `GET /stable/search-symbol?query=` (ticker-like text) or `/stable/search-name?query=` | `symbol`, `name`, `exchange` |
| Fundamentals | `GET /stable/income-statement`, `/balance-sheet-statement`, `/cash-flow-statement`, `/key-metrics`, `/ratios` `?symbol=&period=annual\|quarter&limit=` (cached 6 h) | `date`, `fiscalYear` (older `calendarYear`), `period`, `reportedCurrency`; `revenue`, `grossProfit`, `ebitda`, `operatingIncome`, `netIncome`, `epsDiluted` (`eps`), `weightedAverageShsOutDil`; `totalAssets`, `totalDebt`, `cashAndCashEquivalents`; `freeCashFlow`; `marketCap`, `enterpriseValue`, `evToEBITDA`† (older `enterpriseValueOverEBITDA`); `priceToEarningsRatio`† (older `priceEarningsRatio`) |
| TTM market values | `GET /stable/key-metrics-ttm?symbol=`†, `/stable/ratios-ttm?symbol=`† | `marketCap`, `enterpriseValueTTM`, `evToEBITDATTM`, `priceToEarningsRatioTTM` (with or without the `TTM` suffix)† |

FMP's `{"Error Message": …}` answers: "Limit Reach" → rate-limited; invalid key → not configured; plan/subscription → not configured.

**Alpha Vantage** (`alphavantage.mjs`, host `www.alphavantage.co`, `GET /query?function=…&apikey=…`; numbers arrive as strings, `"None"` is missing):

| Use | `function=` | Fields read |
|---|---|---|
| Quote, profile | `GLOBAL_QUOTE&symbol=` | `Global Quote` › `02. open`, `03. high`, `04. low`, `05. price`, `06. volume`, `07. latest trading day`, `08. previous close`, `09. change`, `10. change percent` ("0.45%"). No name or currency (STOCKQUOTE name = the ticker). |
| Profile, market values (cached 1 day) | `OVERVIEW&symbol=` | `Name`, `Exchange`, `Currency`, `MarketCapitalization`, `PERatio` (`TrailingPE`), `EVToEBITDA`, `EBITDA`, `52WeekHigh`, `52WeekLow`, `LatestQuarter`; EV = `EVToEBITDA × EBITDA`† (Alpha Vantage has no EV field) |
| Daily history | `TIME_SERIES_DAILY&symbol=&outputsize=compact\|full` | `Time Series (Daily)` › `1. open` … `5. volume` |
| Weekly / monthly | `TIME_SERIES_WEEKLY`, `TIME_SERIES_MONTHLY` | `Weekly Time Series` / `Monthly Time Series`, re-dated to the Monday / the 1st as Excel dates rows |
| FX | `CURRENCY_EXCHANGE_RATE&from_currency=&to_currency=` (latest), `FX_DAILY&from_symbol=&to_symbol=` (a day) | `5. Exchange Rate`, `6. Last Refreshed`; `Time Series FX (Daily)` › `4. close` |
| Search | `SYMBOL_SEARCH&keywords=` | `bestMatches` › `1. symbol`, `2. name` (no exchange) |
| Fundamentals (cached 6 h) | `INCOME_STATEMENT`, `BALANCE_SHEET`, `CASH_FLOW`, `EARNINGS` | `annualReports`/`quarterlyReports` › `fiscalDateEnding`, `reportedCurrency`, `totalRevenue`, `grossProfit`, `ebitda`, `operatingIncome`, `netIncome`, `totalAssets`, `shortLongTermDebtTotal` (else `shortTermDebt + longTermDebt`)†, `cashAndCashEquivalentsAtCarryingValue`, `commonStockSharesOutstanding`, `operatingCashflow − capitalExpenditures`; `annualEarnings`/`quarterlyEarnings` › `reportedEPS` |

Alpha Vantage answers most problems with HTTP 200: `"Note"` or `"Information"` about call frequency → rate-limited; `"Information"` mentioning premium → not configured ("needs a premium plan"); `"Error Message"` → unknown symbol (or, mentioning the apikey, key refused). Its daily-limit message repeats your key: it is never shown or logged (tested).

**Polygon** (`polygon.mjs`, host `api.polygon.io`, key in an `Authorization: Bearer` header, never in the URL):

| Use | Endpoint | Fields read |
|---|---|---|
| History, quote, profile | `GET /v2/aggs/ticker/{T}/range/1/day/{from}/{to}?adjusted=true&sort=asc&limit=50000` | `results` › `o`, `h`, `l`, `c`, `v`, `t` (ms, read as the New York date); quote = last two bars of the last two weeks; profile's 52-week range from a year of bars; no P/E |
| Name, exchange, currency, market cap (cached 1 day) | `GET /v3/reference/tickers/{T}` | `results` › `name`, `primary_exchange` (a MIC), `currency_name`, `market_cap` |
| FX | `GET /v2/aggs/ticker/C:EURUSD/prev` (latest), `…/range/1/day/{from}/{to}` (a day) | `c`, `t` |
| Search | `GET /v3/reference/tickers?search=&active=true&market=stocks&limit=10` | `ticker`, `name`, `primary_exchange` |
| Fundamentals (cached 6 h) | `GET /vX/reference/financials?ticker=&timeframe=annual\|quarterly\|ttm&order=desc&sort=period_of_report_date&limit=`† (Polygon calls this endpoint experimental) | `end_date`, `fiscal_year`, `fiscal_period`, `financials` › `income_statement` › `revenues`, `gross_profit`, `operating_income_loss`, `net_income_loss_attributable_to_parent` (`net_income_loss`), `diluted_earnings_per_share`, `diluted_average_shares`; `balance_sheet` › `assets`, `long_term_debt`† (as total debt), `cash`†; each `{ value, unit }`. No EBITDA, free cash flow, P/E, EV or EV/EBITDA (`#N/A`); `market_cap` from the ticker details, current only. |

`{"status":"NOT_AUTHORIZED"}` or HTTP 403 → not configured ("your plan does not include this data").

**Frankfurter** (`frankfurter.mjs`, host `api.frankfurter.dev`†, no key): `GET /v1/latest?base=EUR&symbols=USD` and `GET /v1/{YYYY-MM-DD}?base=&symbols=` → `{ amount, base, date, rates: { USD } }`; a weekend or holiday answers with the working day before (its date is reported); before 1999-01-04 → no data; 404/422 → unknown currency. (The service also answers at the older `api.frankfurter.app`, which is not on the allow-list.)

## Writing a provider

A provider is one file: `server/market/providers/<name>.mjs`, where `<name>` is lower-case letters, digits and dashes. It exports `createProvider(options)`; `options.apiKey` is `MARKET_API_KEY` and `options.env` the server environment (tests also pass `fetch`, `timeoutMs`, `maxBytes`, `now`). See `server/market/provider.mjs` for the types and helpers, `server/market/providers/fake.mjs` for a complete example, and `fmp.mjs` for one that calls a web service through `server/market/http.mjs` (allow-listed host, guarded fetch, status codes, key scrubbing) and `server/market/fundamentals.mjs` (choosing the statement row, TTM from quarters). Optional methods: `fundamentals(symbol, field, period, fiscalYear)` and `test()` (one cheap call for Test connection). Tests run each adapter against canned JSON with `fixtureFetch` from `server/market/providers/fixtures/index.mjs` (`tests/market/providers.test.ts`); never let a test reach the network.

```js
// server/market/providers/myprovider.mjs
import { aggregate, MarketError, NOT_CONFIGURED_MESSAGE } from '../provider.mjs'

export function createProvider({ apiKey }) {
  return {
    name: 'myprovider',
    // symbol: 'MSFT' or 'XNAS:MSFT' (upper case); start/end: 'YYYY-MM-DD', start <= end,
    // start already moved to the first day of its week (Monday) or month for intervals 1 and 2;
    // interval: 0 daily, 1 weekly, 2 monthly.
    async history(symbol, start, end, interval) {
      if (!apiKey) throw new MarketError('not-configured', NOT_CONFIGURED_MESSAGE)
      const daily = [] // fetch daily bars here: { date, open, high, low, close, volume }, oldest first
      if (!daily.length) throw new MarketError('no-data', `No data for ${symbol} between ${start} and ${end}.`)
      // aggregate() turns daily bars into Excel's weekly/monthly rows if the service cannot.
      return { symbol, name: 'Company name', currency: 'USD', rows: aggregate(daily, interval) }
    },
    async quote(symbol) {
      return { symbol, name: 'Company name', currency: 'USD', price: 0, change: 0, changePercent: 0, volume: 0, marketCap: null, asOf: 'YYYY-MM-DD' }
    },
  }
}
```

### Exchange rates (`fx`)

FXRATE and FXCONVERT call the provider's optional `fx(from, to, date)`. A provider without it makes them `#N/A` with "The market-data provider … has no exchange rates"; stock functions keep working.

```js
    // from, to: three-letter ISO 4217 codes, upper case, never equal (the browser answers 1 itself).
    // date: 'YYYY-MM-DD', or null for the latest rate.
    async fx(from, to, date) {
      // Ask the service for the rate on `date` (or the latest). Most services quote against one base
      // currency (often USD or EUR): fetch both legs and divide, rate = units of `to` per unit of `from`.
      // On a day without a fixing (weekend, holiday) return the last earlier rate and *its* date.
      const rate = 0.92, rateDate = '2024-06-28'
      if (!rate) throw new MarketError('no-data', `No ${from}/${to} rate on ${date}.`)
      // Unknown codes: throw new MarketError('not-found', `Unknown currency ${from}.`)
      return { from, to, rate, date: rateDate }
    },
```

Return the rate as a plain number (`rate > 0`), at the precision the service gives; the browser checks the shape and drops anything else. The route caches a latest rate for 60 s and a dated one for 10 minutes, and the workbook keeps every answer until **Refresh Market Data**, so a provider is asked at most once per pair and day per session.

Error codes (`MarketError(code, message)`): `not-configured`, `not-found`, `no-data`, `rate-limited`, `upstream`, `invalid-request`. Anything else thrown becomes a generic `upstream` error.

Weekly rows are dated by their first trading day and monthly rows by the first day of the month; open is the first open, close the last close, high/low the extremes and volume the sum — the definitions on Microsoft's STOCKHISTORY page.

## Trying it without a provider

`MARKET_FAKE=1 npm run dev` uses `server/market/providers/fake.mjs` (and ignores `FX_PROVIDER`): generated, deterministic prices (seeded per symbol, weekdays from 2000-01-03, nothing after today). Symbols containing `INVALID` are reported as unknown. Exchange rates exist for 20 major currencies (`FX_BASE`: USD, EUR, GBP, JPY, CHF, CAD, AUD, …), drift smoothly by date around 2025 levels, use Friday's rate at weekends, and are consistent across pairs (EUR→GBP = USD→GBP ÷ USD→EUR); other codes are unknown. Fundamentals are generated too (`fakeStatements`): calendar fiscal years 2000 to the last one ended, revenue growing 7% a year from a level seeded by the ticker, the other lines fixed shares of it, quarters 23/24/25/28% of the year; market values current only. The production server refuses the fake provider. Tests use it too (`tests/finance/`, `tests/market/`, the e2e server).

## The Stocks data type (Data > Stocks)

Data > Stocks (src/linked) turns company names or tickers in the selected cells into linked Stocks cells; `=A2.Price`, `=A2.[52 week high]` and `=FIELDVALUE(A2,"Price")` read their fields. It uses two more routes of the same loopback-only proxy (same Host/Origin checks, rate limit and caches):

- `GET /api/market/search?q=Microsoft` → `{ ok: true, data: [{ symbol, name, exchange }] }`, best first, at most 10. `q` is 1–60 letters, digits, spaces and `. , & ' -`. Cached 10 minutes.
- `GET /api/market/profile?symbols=MSFT,XNAS:AAPL` (1–20 symbols) → `{ ok: true, data: [{ symbol, ok: true, profile } | { symbol, ok: false, error }] }`. A profile is `{ symbol, name, exchange, currency, price, change, changePercent, marketCap, volume, high52, low52, pe, open, high, low, previousClose, lastTradeTime }` (numbers a service lacks are null; `lastTradeTime` ISO 8601). Each symbol is cached like a quote (60 s); "not configured" and rate limits fail the whole request.

A provider adds them as two optional methods:

```js
    async search(query) { return [{ symbol: 'MSFT', name: 'Microsoft Corp', exchange: 'XNAS' }] },
    async profile(symbol) { return { symbol: 'MSFT', name: 'Microsoft Corp', exchange: 'XNAS', currency: 'USD', price: 0, change: null, /* … */ lastTradeTime: null } },
```

Without them (and with the `none` provider) Data > Stocks shows the provider's message and changes nothing. The fake provider answers both: profiles from its generated price paths (52-week range from the last 252 bars, a fixed P/E per symbol), a small directory of real company names (MSFT, AAPL, GOOGL/GOOG, AMZN, NVDA, META, TSLA, IBM, KO, JPM, MU) with made-up numbers, and any 1–5 capital letters as a ticker. Entities are kept in the workbook (`SHEET_LINKED_DATA_PLUGIN`) and refreshed by Data > Refresh Linked Data or Refresh All Connections.
