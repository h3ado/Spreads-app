# Data connections

Data > **Get Data** loads data from outside the workbook into cells or into a DuckDB data table, and keeps the connection so it can be refreshed:

| Get Data | What it reads |
| --- | --- |
| From URL (CSV/JSON) | A CSV or JSON file at an http(s) address |
| From REST API | JSON (or CSV) from an API, optionally with credentials held by the server |
| From Google Sheets | A Google Sheet shared as "Anyone with the link" or published to the web (the normal sheet URL is turned into its CSV export address) |
| From Database (Postgres) | A read-only SQL query on a database configured on the server |

Data > **Connections** lists the workbook's connections with their status (last refresh, rows, last error) and Refresh / Edit / Delete; **Refresh All Connections** refreshes every one. Before loading, **Preview** shows the first 100 rows with each column's detected type (text, number, TRUE/FALSE, date, date & time), which can be changed.

The browser never fetches the data itself: it asks the app's own server (`POST /api/connections/fetch`, `server/connections/`), in development (`npm run dev`) and production (`npm run serve`) alike. The page has no network access to the data source and never sees a credential.

## Where the result goes

- **Cells**: a header row (bold) and the rows, from a top-left cell you pick. Numbers stay numbers, dates become date-formatted serial numbers, TRUE/FALSE stay booleans, codes with leading zeros (`007`) and numbers longer than 15 digits stay text. *As a table* makes the result a table with filter buttons; it is replaced (same name) on each refresh.
  - A refresh clears what the previous refresh wrote and is not covered by the new result; nothing outside the old and new areas changes.
  - If the new result would cover other non-empty cells, the app asks first (a timed refresh never overwrites; it records the reason as the connection's error).
  - Each refresh into cells is one undo step (cells, table and the connection's status together).
- **Data table (DuckDB)**: the rows are loaded into a data table of the Data panel, usable from `=SQL()`, pivots and the viewer. A refresh replaces its rows (not undoable, like refreshing a data table from a file).

## Refreshing

- **Only when I refresh** (default), **When the workbook opens**, or **Every N minutes while open** (1 to 1440).
- Timed refreshes pause while the browser tab is hidden (one that fell due runs when it is shown again), never overlap (a slow one is not started again; the next is counted from when it finished), and back off after errors (the wait doubles per failure in a row, up to 8x the interval).
- A workbook opened from a file does **not** refresh by itself until you click *Allow automatic refresh* in the Connections panel (it opens with that question). Connections you create or edit in the session are allowed straight away.
- A refresh marks the workbook as changed (unsaved), like any edit.

## Server setup (`.env.local`)

Everything secret lives in `.env.local` next to `package.json` (never committed). The server reads only variables starting with `CONN_` (and the AI and market ones). Restart `npm run dev` / `npm run serve` after changing it.

### Named sources

A workbook names a **source**; the server looks it up. Source names are the part between `CONN_` and `_URL`, lower-cased (`CONN_WAREHOUSE_URL` -> `warehouse`).

```sh
# A Postgres database: source "warehouse"
CONN_WAREHOUSE_URL=postgres://report_reader:<password>@db.internal.example:5432/sales

# A REST API: source "crm". Requests go to paths under this URL only.
CONN_CRM_URL=https://api.crm.example/v2/
# Sent as "Authorization: Bearer <token>"
CONN_CRM_TOKEN=<token>
# Or any headers, as a JSON object
CONN_CRM_HEADERS={"X-Api-Key":"<key>"}
```

`GET /api/connections/sources` gives the browser the names and kinds only (`[{ "name": "crm", "kind": "rest" }]`), which the connection editor offers in its source list. URLs, passwords, tokens and headers are never sent to the browser, written to the workbook, or logged; error messages are scrubbed of them.

Use a database user that can only read what the workbook should see. The server adds its own safety on top (below), but database permissions are the real boundary.

### Limits

| Variable | Default | Meaning |
| --- | --- | --- |
| `CONN_MAX_ROWS` | 1000000 | Rows returned at most (the result says when it was cut) |
| `CONN_MAX_BYTES` | 52428800 (50 MB) | Bytes downloaded at most (after decompression) |
| `CONN_TIMEOUT_MS` | 30000 | Whole request, and the Postgres statement timeout |
| `CONN_ALLOW_PRIVATE` | off | `1` lets connections reach private, loopback and link-local addresses (an intranet server, `localhost`) |

At most 4 fetches run at once.

## Security

- **SSRF guard** (URL, REST and Google Sheets): only `http`/`https`; no `user:password@` in URLs; the host is resolved and every address checked, refusing loopback, private (10/8, 172.16/12, 192.168/16, fc00::/7), link-local (169.254/16 including cloud metadata, fe80::/10), carrier-grade NAT, multicast and reserved ranges, IPv4-mapped/NAT64/6to4 forms included, unless `CONN_ALLOW_PRIVATE=1`. The socket connects to the address that was checked (no DNS rebinding between check and connect). Redirects are followed by hand, at most 5, each checked the same way; a source's credentials are dropped if a redirect leaves its origin.
- **REST sources**: the workbook gives a path, which must stay on the source's origin and under its path (`../` and absolute URLs are refused), so a workbook cannot send the token elsewhere. The browser cannot send headers at all.
- **Postgres**: one statement only (checked outside strings, quoted names, dollar quotes and comments, and the query always uses Postgres' extended protocol, which refuses a second statement); only SELECT / WITH / VALUES / TABLE; run inside `BEGIN READ ONLY` with `SET LOCAL statement_timeout` and always rolled back; values only as `$1, $2…` parameters; the row cap is applied in the database (`LIMIT`). Values come back as text and are converted by type: numbers (int8/numeric with more than 15 digits stay text), booleans, dates and timestamps as dates (timestamps in UTC), json as text.
- The endpoint has the same Host/Origin checks as the AI proxy and listens on 127.0.0.1.

## Formats

- **CSV**: RFC 4180 quoting (quoted delimiters, doubled quotes, line breaks inside quotes), CRLF/LF/CR, a byte-order mark; delimiter detected (comma, tab, semicolon, pipe) or chosen; optional header row; encodings utf-8, utf-16le/be, windows-1252, iso-8859-1/15, shift_jis, gb18030, big5, euc-kr. Parsed as the bytes arrive; the download stops at the row cap.
- **JSON**: an array of objects (nested objects become dotted columns such as `address.city`, arrays become JSON text), an array of arrays (first row the header when *Header row* is on), or an array of plain values. *Records at* takes a path such as `$.data.items` or `results[0].rows`; without one, the document itself or its first array property is used.

## Excel files

Connections are saved with the workbook (`SHEET_CONNECTIONS_PLUGIN` in `.sheet`) and in exported `.xlsx` files as a custom XML part (`urn:spreadsheet-app:connections`), which Excel keeps; importing the file here brings them back (sheet references matched by name). Excel itself sees only the loaded values: no Excel `connections.xml`/`queryTable` is written, because Excel's web queries import HTML tables, not CSV or JSON.

## Large imports

`CONNECTIONS_BENCH=1 npx vitest run tests/connections/bench.test.ts` (rows: `CONNECTIONS_BENCH_ROWS`, default 200,000) serves a generated CSV from 127.0.0.1 and loads it. On an Apple M3 Pro, Node 24, 200,000 rows x 6 columns (11.6 MB CSV, 12.7 MB JSON answer):

| Step | Time |
| --- | --- |
| Server: download, parse, type, JSON answer | 0.5 s |
| Browser-side JSON parse | 0.04 s |
| Refresh into a sheet (fetch + write, one undo step), headless engine | 1.4 s |
| Refresh again over the previous result | 1.9 s |
| Undo of that refresh | 0.7 s |
| DuckDB: rows to CSV + `read_csv` into a table | 0.1 s + 0.2 s |

The server keeps one copy of the parsed rows and writes the answer a batch of rows at a time (no single JSON string of the whole result). The browser grid itself (rendering, the formula worker receiving the cells) adds time on top of the headless figures. For results this large, the DuckDB destination plus `=SQL()` or a pivot is the faster choice.

## For development

`window.__connections` (dev builds) is the controller: `list()`, `draft(kind)`, `save(connection)`, `refresh(id, { interactive })`, `refreshAll()`, `preview(connection)`, `schedule()`.
