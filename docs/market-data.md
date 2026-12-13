# Market data: STOCKHISTORY, STOCKQUOTE, FXRATE and FXCONVERT

The app has four market-data functions:

- `=STOCKHISTORY(stock, start_date, [end_date], [interval], [headers], [property0], ...)` — Excel's function, with Excel's signature: interval 0 daily, 1 weekly, 2 monthly; headers 0 none, 1 a header row (default), 2 the instrument and a header row; properties 0 Date, 1 Close, 2 Open, 3 High, 4 Low, 5 Volume (default Date and Close). It spills one row per period, oldest first. Weekly and monthly rows start with the period that contains `start_date`, so the first date can be earlier than `start_date`. Dates are returned as serial numbers without a format, as in Excel.
- `=STOCKQUOTE(symbol, [field])` — **this app's own function, not Excel's** (Excel uses the Stocks data type). Fields: `price` (default), `change`, `changePercent`, `volume`, `marketCap`, `name`, `currency` (or 0–6 in that order).
- `=FXRATE(from, to, [date])` — **this app's own function** (Excel uses the Currencies data type): how many units of `to` one unit of `from` buys, e.g. `=FXRATE("USD","EUR")` ≈ 0.92. `from`/`to` are three-letter ISO 4217 codes; `date` (a date serial or date text) asks for that day's rate, and a day without one (a weekend, a holiday) gets the last rate before it. Without a date it is the latest rate **at the time it was first fetched**, kept until you refresh. The same currency on both sides is 1 without asking the server.
- `=FXCONVERT(amount, from, to, [date])` — **this app's own function**: `amount × FXRATE(from, to, date)`. Any argument can be a range; the result spills (one value per amount/date), e.g. `=FXCONVERT(B2:B20,"EUR","USD",A2:A20)` converts each dated cash flow at its own day's rate.

Results:

| Situation | Cell |
|---|---|
| Waiting for the server | `#GETTING_DATA` |
| Malformed symbol, currency code, date, option, end before start, range too long | `#VALUE!` |
| No provider configured | `#N/A` — selecting the cell (and the first failure of the session) shows "Market data provider not configured — see docs/market-data.md" |
| Unknown symbol or currency, no data in the range, provider error, rate limit, a provider without exchange rates | `#N/A` with the reason as a message |

## No provider is configured by default

Out of the box the server uses the `none` provider: every request fails with the message above. **The app never contacts a market-data service until you choose one.** Choosing a provider is a decision about licensing and cost, so it is left to you.

## How it works

```
formula worker ──(private MessagePort)──> UI thread ──POST /api/market/history|quote|fx──> app server ──> provider
```

- The formula engine runs in a Web Worker and never fetches anything. A new request shows `#GETTING_DATA`; the UI thread (`src/finance/market/host.ts`) answers it and the sheet recalculates.
- Answers are cached per request (function + arguments, e.g. symbol, dates, interval; for FX the pair and the date or "latest") in memory **and in the workbook** (the `SHEET_FINANCE_PLUGIN` resource), so a reopened workbook shows its last values offline, without any request.
- Nothing is refetched on edits or recalculation. **Finance > Refresh Market Data > Refresh All** refreshes every market-data request in the workbook; **Refresh Selected Cells** refreshes the formulas in the selection. A failed refresh keeps the old values.
- `.xlsx` export: STOCKHISTORY is written as `_xlfn.STOCKHISTORY` dynamic-array formula with its cached spilled values (Excel 365 refreshes it); STOCKQUOTE, FXRATE and FXCONVERT are written as their last values, with a line in the export report.

The server route (`server/market-proxy.mjs`) is mounted in the Vite dev server and in `npm run serve`, next to the AI proxy. It:

- accepts only requests from the app's own page (same Host/Origin checks as the AI proxy; the production server binds to 127.0.0.1);
- validates every request (`server/market/validate.mjs`): ticker symbols only (`MSFT`, `XNAS:MSFT`, letters, digits and `. - = ^`), three-letter currency codes (two different ones), ISO dates, interval 0–2, ranges at most 20 years daily / 50 weekly / 100 monthly, small JSON bodies, no extra fields;
- shares identical requests in flight, caches answers (quotes and latest exchange rates 60 s, history and dated rates 10 min) and rate-limits calls that reach the provider (`MARKET_RATE_LIMIT` per minute, default 60);
- never passes a provider's raw error text to the browser, only the messages a provider deliberately raises.

## Choosing a provider

Settings go in `.env.local` at the project root (read by the server only, never bundled into the page):

```
MARKET_PROVIDER=myprovider
MARKET_API_KEY=...
MARKET_RATE_LIMIT=60
```

Restart `npm run dev` / `npm run serve` after changing them. An unknown or broken provider falls back to `none` with a console message.

## Writing a provider

A provider is one file: `server/market/providers/<name>.mjs`, where `<name>` is lower-case letters, digits and dashes. It exports `createProvider(options)`; `options.apiKey` is `MARKET_API_KEY` and `options.env` the server environment. See `server/market/provider.mjs` for the types and helpers, and `server/market/providers/fake.mjs` for a complete example.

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

`MARKET_FAKE=1 npm run dev` uses `server/market/providers/fake.mjs`: generated, deterministic prices (seeded per symbol, weekdays from 2000-01-03, nothing after today). Symbols containing `INVALID` are reported as unknown. Exchange rates exist for 20 major currencies (`FX_BASE`: USD, EUR, GBP, JPY, CHF, CAD, AUD, …), drift smoothly by date around 2025 levels, use Friday's rate at weekends, and are consistent across pairs (EUR→GBP = USD→GBP ÷ USD→EUR); other codes are unknown. The production server refuses the fake provider. Tests use it too (`tests/finance/`).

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
