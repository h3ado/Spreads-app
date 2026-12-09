# Market data: STOCKHISTORY and STOCKQUOTE

The app has two market-data functions:

- `=STOCKHISTORY(stock, start_date, [end_date], [interval], [headers], [property0], ...)` — Excel's function, with Excel's signature: interval 0 daily, 1 weekly, 2 monthly; headers 0 none, 1 a header row (default), 2 the instrument and a header row; properties 0 Date, 1 Close, 2 Open, 3 High, 4 Low, 5 Volume (default Date and Close). It spills one row per period, oldest first. Weekly and monthly rows start with the period that contains `start_date`, so the first date can be earlier than `start_date`. Dates are returned as serial numbers without a format, as in Excel.
- `=STOCKQUOTE(symbol, [field])` — **this app's own function, not Excel's** (Excel uses the Stocks data type). Fields: `price` (default), `change`, `changePercent`, `volume`, `marketCap`, `name`, `currency` (or 0–6 in that order).

Results:

| Situation | Cell |
|---|---|
| Waiting for the server | `#GETTING_DATA` |
| Malformed symbol, date, option, end before start, range too long | `#VALUE!` |
| No provider configured | `#N/A` — selecting the cell (and the first failure of the session) shows "Market data provider not configured — see docs/market-data.md" |
| Unknown symbol, no data in the range, provider error, rate limit | `#N/A` with the reason as a message |

## No provider is configured by default

Out of the box the server uses the `none` provider: every request fails with the message above. **The app never contacts a market-data service until you choose one.** Choosing a provider is a decision about licensing and cost, so it is left to you.

## How it works

```
formula worker ──(private MessagePort)──> UI thread ──POST /api/market/history|quote──> app server ──> provider
```

- The formula engine runs in a Web Worker and never fetches anything. A new request shows `#GETTING_DATA`; the UI thread (`src/finance/market/host.ts`) answers it and the sheet recalculates.
- Answers are cached per request (function + arguments, e.g. symbol, dates, interval) in memory **and in the workbook** (the `SHEET_FINANCE_PLUGIN` resource), so a reopened workbook shows its last values offline, without any request.
- Nothing is refetched on edits or recalculation. **Finance > Refresh Market Data > Refresh All** refreshes every market-data request in the workbook; **Refresh Selected Cells** refreshes the formulas in the selection. A failed refresh keeps the old values.
- `.xlsx` export: STOCKHISTORY is written as `_xlfn.STOCKHISTORY` dynamic-array formula with its cached spilled values (Excel 365 refreshes it); STOCKQUOTE is written as its last value.

The server route (`server/market-proxy.mjs`) is mounted in the Vite dev server and in `npm run serve`, next to the AI proxy. It:

- accepts only requests from the app's own page (same Host/Origin checks as the AI proxy; the production server binds to 127.0.0.1);
- validates every request (`server/market/validate.mjs`): ticker symbols only (`MSFT`, `XNAS:MSFT`, letters, digits and `. - = ^`), ISO dates, interval 0–2, ranges at most 20 years daily / 50 weekly / 100 monthly, small JSON bodies, no extra fields;
- shares identical requests in flight, caches answers (quotes 60 s, history 10 min) and rate-limits calls that reach the provider (`MARKET_RATE_LIMIT` per minute, default 60);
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

Error codes (`MarketError(code, message)`): `not-configured`, `not-found`, `no-data`, `rate-limited`, `upstream`, `invalid-request`. Anything else thrown becomes a generic `upstream` error.

Weekly rows are dated by their first trading day and monthly rows by the first day of the month; open is the first open, close the last close, high/low the extremes and volume the sum — the definitions on Microsoft's STOCKHISTORY page.

## Trying it without a provider

`MARKET_FAKE=1 npm run dev` uses `server/market/providers/fake.mjs`: generated, deterministic prices (seeded per symbol, weekdays from 2000-01-03, nothing after today). Symbols containing `INVALID` are reported as unknown. The production server refuses the fake provider. Tests use it too (`tests/finance/`).
