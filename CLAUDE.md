# Spreadsheet App

An Excel-class spreadsheet for personal/internal use. Goal: match Excel's formulas and charts as deeply as possible, and beat it on AI, big-data speed, live collaboration, and finance features.

## Priorities

- **Browser first.** The web app is the product being worked on. The Electron wrapper in `electron/` works (menus, native open/save) but gets no new effort until the user asks; don't break it, don't extend it.
- **Open-source Univer only.** Use `@univerjs/*` (Apache-2.0). Never add `@univerjs-pro/*` packages: they are commercial and watermark the app. Charts, pivots, xlsx, and collaboration are built in this repo instead.
- **Commit and push after every change.** The user asked for each change to be committed and pushed to GitHub (`origin`, branch `main`) as it lands, without being asked again.
- Imported `.xlsx`/`.csv` files are never written back to. Save creates a native `.sheet` file; Excel output is an explicit Export.

## Commands

- `npm run dev` — web app at http://localhost:5173
- `npm test` — Vitest unit tests (`tests/`); heavy benchmarks are opt-in: `WHATIF_BENCH=1`, `AUDIT_BENCH=1`
- `npm run serve` — production server (built app + AI proxy) on 127.0.0.1:4173
- `npm run typecheck` — TypeScript
- `npm run build` — production web build to `dist/`
- `npm run desktop` — build, then run the Electron wrapper

In dev builds `window.__sheet` is the Univer facade API (`univerAPI`), for tests and console use.

## Layout

- `src/app/` — shell UI (`App.tsx`), platform file access (`files.ts`)
- `src/univer/` — grid setup (`setup.ts`) and the formula Web Worker (`worker.ts`)
- `src/charts/` — charts: pure option builders in `options/`, Univer glue in `controller.ts`, editor in `editor/`
- `src/functions/` — custom and corrected spreadsheet functions (loaded on both threads)
- `src/tools/` — data tools (one folder per tool: pure `logic.ts`, `command.ts`, `ui.tsx`)
- `src/whatif/` — what-if analysis and its in-worker scratch evaluator
- `src/data/` — DuckDB data tables, viewer, pivot tables, slicers
- `src/audit/` — formula auditing and its in-worker reference graph
- `src/ai/` — assistant panel, agent loop, tools, =AI(); `server/` — local Claude proxy (dev and prod)
- `src/io/` — file formats: native `.sheet` JSON, xlsx (ExcelJS, lazy-loaded), csv
- `electron/` — desktop wrapper (parked)
- `tests/` — unit tests; `tests/parity/` checks formulas against Excel's documented results
- `scripts/` — function audit, formula fuzzers, parity diff
- `docs/function-coverage.md` — generated coverage report

Custom functions must be registered in both `setup.ts` (UI thread) and `worker.ts` (where formulas calculate).

## Roadmap

1. **Foundation** — done: grid, formulas, formatting, open/save, xlsx/csv import and export.
2. **Formula parity** — mostly done (merged 2026-12-07). 508 of the 533 functions on Microsoft's list calculate; the other 25 are unsupported on purpose with reasons (`docs/function-coverage.md`, regenerate with `node scripts/function-audit.mjs`). `src/functions/engine-guard.ts` stops any exception in one formula from halting all recalculation (stock Univer froze on `=SWITCH()` and a few malformed LET/DROP/LOOKUP calls). The parity suite in `tests/parity/` runs 903 Excel-documented cases on the real engine headless in Node; the known differences were later reduced to one (see Formula auditing below). Dynamic-array formulas and LET/LAMBDA parameters round-trip through `.xlsx`. Checked in real Excel 16.115 on 2026-12-07: files open without repair, spills fill their ranges, and one-cell formulas that do array maths (`=SUM(A1:A5*B1:B5)`) are exported as dynamic-array formulas by `needsArrayEvaluation` in `src/io/xlsx.ts` (without that mark Excel silently returns a different number). That copy of Excel is unlicensed and only has the Excel 2016 function set, so Excel 2019+ functions (IFS, XLOOKUP, FILTER, LET…) show `#NAME?` there and could not be checked. `WEBSERVICE` exists but is off until `configureWebService({ enabled: true })` is called, because it can send cell contents to other sites. Still to do: Goal Seek, Data Tables, Scenario Manager, Remove Duplicates, Text to Columns; FORECAST.ETS and GROUPBY/PIVOTBY are unchecked against Excel's own numbers.
3. **Charts** — done (merged 2026-12-07): 17 chart families built on Apache ECharts in `src/charts/`, inserted from the ribbon's Insert tab or the cell context menu, edited in a side panel, live-updating, undoable. A chart is a Univer floating-DOM drawing whose `data` holds the `ChartSpec`, so it is saved inside the `.sheet` snapshot (`SHEET_DRAWING_PLUGIN` resource). The implementation is a lazy chunk (`src/charts/runtime.ts`); `window.__charts` is the controller in dev builds. Not built: sparklines, map/3-D/pivot charts, multi-area source ranges, per-series data-label controls, dark mode, chart export to `.xlsx`.
- **Data tools** — done (merged 2026-12-08) in `src/tools/`: Remove Duplicates, Text to Columns, Flash Fill (program synthesis by example), row/column grouping with an outline gutter, Subtotal, Advanced Filter, Consolidate, Advanced Sort (colour, custom lists, left-to-right). State lives in the `SHEET_DATA_TOOLS_PLUGIN` resource; `window.__tools` drives each tool in dev. Gaps: no Flash Fill preview, outline not drawn inside frozen panes, Advanced Filter and AutoFilter not reconciled, outline groups not written to `.xlsx`.
- **What-if analysis** — done (merged 2026-12-08) in `src/whatif/`: Goal Seek (bracket + Brent), live one- and two-variable Data Tables, Scenario Manager with summary sheet, Forecast Sheet. All four use a scratch evaluator inside the formula worker (`src/whatif/scratch.ts`, reached over Univer's RPC channel) that evaluates trial inputs without touching the workbook or undo stack; it relies on protected members of `@univerjs/engine-formula` 1.6.3, so re-test it before upgrading Univer. State lives in the `SHEET_WHATIF_PLUGIN` resource; `window.__whatif` drives each tool in dev. Gaps: reference fields are plain inputs (not Univer's range selector), a paste spilling into a data table is not refused, forecast chart has no dashed line or confidence band, nothing written to `.xlsx`.
- **Formula auditing** — done (merged 2026-12-08) in `src/audit/`: trace precedents/dependents with an arrow overlay, Evaluate Formula, Watch Window, error checking with corner triangles (plus an optional hard-coded-number model check), Show Formulas, Name Manager with named LAMBDAs, manual/iterative calculation, Go To Special. The reference graph (`src/audit/graph.ts`, built in the worker by `src/audit/engine.ts`) uses the engine's own parse, not formula text. Ten of the eleven known formula differences are fixed by `src/functions/rewrite.ts` + `rewrite-install.ts`, which wrap the engine's lexer on both threads so it parses rewritten text (`X#` -> `ANCHORARRAY(X)`, LAMBDA calls reduced) while cells keep what the user typed; `src/functions/if-text.ts` fixes IF on text conditions. The last one, the intersection of ranges that share no cell (`=SUM(C2:C4 D5:D6)`), now gives `#NULL!` through `rewriteIntersections`; the parity suite has no known differences left. These wrappers and the audit engine use internal members of `@univerjs/engine-formula` 1.6.3: re-run the parity suite before upgrading Univer. Audit shortcuts use Control on macOS (Cmd+[ and Cmd+` belong to the browser).
- **Excel file fidelity** — merged 2026-12-08 in `src/io/xlsx/` (one module per part; resource shapes documented in `src/io/xlsx/README.md`): defined names, conditional formatting, data validation, notes and threaded comments, hyperlinks, tables, AutoFilter, pictures, charts (classic and chartEx), outline, protection, print settings (`SHEET_PRINT_SETTINGS_PLUGIN`, owned by `src/io/print-settings.ts`), theme/view/calculation, rich text, data tables/scenarios/watches; `.xls`/`.ods`/`.xlsb` import through SheetJS CE (installed from cdn.sheetjs.com, lazy); encrypted-file import with WebCrypto (`src/io/crypto.ts`). Every import/export produces a report shown in a panel. `node scripts/xlsx-excel-check.mjs <dir>` writes one file per part plus CHECKLIST.txt for checking in real Excel. Checked in Excel 16.115 on 2026-12-08: all 20 check files open with no repair prompt, and all chart types draw (classic and the seven Office 2016 types). Office 2016 chart types need the chart style + colour parts, unique shape ids, and `Requires="cx1"` (2015/9/8 namespace) on every one including funnel; `scripts/xlsx-chartex-variants.mjs` rebuilds the variant files used to find this. `chartEx: 'classic'` exports them as classic stand-ins instead. Formulas referencing other workbooks export as their cached values. Not done: password-protected export.
- **Chart extras** — merged 2026-12-08: sparklines (`src/charts/sparklines/`, drawn by a Univer `SheetExtension`, state in `SHEET_SPARKLINE_PLUGIN`, Excel `x14:sparklineGroups` both ways), trendlines (`src/charts/trend.ts`), error bars, per-series/per-point formatting (editor Series tab), time-scaled date axes and axis extras, title linked to a cell, chart templates (localStorage + JSON), map charts (world and US; outline data NOT shipped yet: `node scripts/fetch-map-data.mjs` downloads Natural Earth 1:110m into `public/maps/`, pending user approval), chart theme setting (light default). Chart spec is now version 2 with migration. Excel check files 18-22 written by `scripts/xlsx-excel-check.mjs` have NOT yet been opened in real Excel. Data table under a chart (column, bar, line, area, combo; `src/charts/options/datatable.ts`, `c:dTable` both ways) merged 2026-12-09; check file 23 not yet opened in Excel.
4. **Big data and pivots** — done (merged 2026-12-08) in `src/data/`: DuckDB-WASM (lazy; worker and WASM served from the app's own origin) holds imported CSV/TSV/Parquet/JSON tables outside the grid; Data panel, virtualised viewer with sort/filter/stats/ad-hoc SQL; pivot tables written into ordinary cells (10 aggregates, 7 "show values as", grouping, Top N, subtotals), slicers and timelines as floating objects, pivot charts; `=SQL(query, args…)` (`src/functions/sql.ts`, SELECT-only, guarded, reaches the database from the formula worker over a MessagePort). State is the `SHEET_DATA_PLUGIN` resource; table data is embedded as Parquet when the workbook's tables total ≤ 32 MB, otherwise kept in browser storage (OPFS) with a re-link prompt elsewhere. `await window.__dataReady()` gives the controller in dev. DuckDB's Parquet and JSON extensions are bundled in `public/duckdb-extensions/` (official signed builds; re-run `node scripts/fetch-duckdb-extensions.mjs` after upgrading `@duckdb/duckdb-wasm`, since the DuckDB version is part of the path). Open issues: `@duckdb/duckdb-wasm` is a `-dev` build; pivots do not follow inserted rows/columns; no calculated fields; data-table pivots refresh manually.
5. **AI assistant** — merged 2026-12-08 in `src/ai/` + `server/`: a Claude side panel (Start tab button, Cmd/Ctrl+K, which replaces Univer's Insert Link shortcut) with 22 tools (9 read, 13 write); every write is a proposal applied as one undo step only after the user approves; workbook contents are treated as untrusted data; `=AI(prompt, ...)` with result caching, a 200-call session cap, and opt-in consent for workbooks opened from files. Messages API with a manual loop in the browser (not Managed Agents: tools act on the live workbook and need per-change approval). Credentials never reach the browser: `server/ai-proxy.mjs` (dev: Vite plugin; prod: `npm run serve`, 127.0.0.1:4173) holds them via the SDK's zero-arg client (`ant auth login`, or `ANTHROPIC_API_KEY` in `.env.local`), pins `claude-opus-5-5`, adds server-side fallbacks (`fallbacks: "default"`), checks Host/Origin, binds to localhost. `AI_FAKE=1 npm run dev` swaps in a scripted stand-in; `node scripts/ai-smoke.mjs` is the live check (a few low-effort requests); `node scripts/ai-check-dist.mjs` asserts no key is in `dist/`. NOT yet run against the real API: no credentials on this machine as of 2026-12-08.
### Phase 2 (planned 2026-12-09, built in this order)

- **Wave 1 (in progress):** Finance in `src/finance/` (STOCKHISTORY and quotes through a pluggable provider behind a `server/` route, model checks, DCF/LBO/3-statement/loan templates, finance formats); Print and PDF in `src/print/` (pagination, page setup, Page Break Preview, browser print, PDF export with pdf-lib).
- **Wave 2:** Solver (HiGHS WASM for linear/integer, GRG-style for nonlinear) and Analysis ToolPak in `src/analysis/`; faster recalculation (profile first; target 50k formulas in under 1 s after one edit).
- **Wave 3:** workbook management (cell styles, themes, protection screens, autosave and version history, template gallery, custom views), command palette, shortcut parity, app dark mode, installable PWA; objects and form controls in `src/objects/`.
- **Wave 4:** `=PY()` with Pyodide, script editor, macro recorder, user-defined functions.
- **Wave 5:** data connections, workbook compare, spreadsheet tests, live references to other workbooks.
- **Wave 6:** live collaboration (own WebSocket mutation sync, presence, @mentions, share links).
- **Leftover gaps:** map outline data (download awaits approval); Excel check of files 18-23.

Out of scope: VBA macros, Power Query/Power Pivot.

## Verification

Formula correctness is checked against real Excel: `.xlsx` files store Excel's last-calculated value per formula cell, and the importer keeps it (`v` next to `f`), so a recalculation can be diffed against it.
