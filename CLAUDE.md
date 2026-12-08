# Spreadsheet App

An Excel-class spreadsheet for personal/internal use. Goal: match Excel's formulas and charts as deeply as possible, and beat it on AI, big-data speed, live collaboration, and finance features.

## Priorities

- **Browser first.** The web app is the product being worked on. The Electron wrapper in `electron/` works (menus, native open/save) but gets no new effort until the user asks; don't break it, don't extend it.
- **Open-source Univer only.** Use `@univerjs/*` (Apache-2.0). Never add `@univerjs-pro/*` packages: they are commercial and watermark the app. Charts, pivots, xlsx, and collaboration are built in this repo instead.
- **Commit and push after every change.** The user asked for each change to be committed and pushed to GitHub (`origin`, branch `main`) as it lands, without being asked again.
- Imported `.xlsx`/`.csv` files are never written back to. Save creates a native `.sheet` file; Excel output is an explicit Export.

## Commands

- `npm run dev` — web app at http://localhost:5173
- `npm test` — Vitest unit tests (`tests/`)
- `npm run typecheck` — TypeScript
- `npm run build` — production web build to `dist/`
- `npm run desktop` — build, then run the Electron wrapper

In dev builds `window.__sheet` is the Univer facade API (`univerAPI`), for tests and console use.

## Layout

- `src/app/` — shell UI (`App.tsx`), platform file access (`files.ts`)
- `src/univer/` — grid setup (`setup.ts`) and the formula Web Worker (`worker.ts`)
- `src/charts/` — charts: pure option builders in `options/`, Univer glue in `controller.ts`, editor in `editor/`
- `src/functions/` — custom and corrected spreadsheet functions (loaded on both threads)
- `src/io/` — file formats: native `.sheet` JSON, xlsx (ExcelJS, lazy-loaded), csv
- `electron/` — desktop wrapper (parked)
- `tests/` — unit tests

Custom functions must be registered in both `setup.ts` (UI thread) and `worker.ts` (where formulas calculate).

## Roadmap

1. **Foundation** — done: grid, formulas, formatting, open/save, xlsx/csv import and export.
2. **Formula parity** — next. Measured 2026-12-07 on Univer 1.6.3: 540 function names declared, about 520 calculate. Not implemented (return `#NAME?`): the 7 `CUBE*` functions, `FORECAST.ETS` and its 3 variants, `INFO`, `ISOMITTED`, `RTD`, `PHONETIC`, `CALL`, `REGISTER.ID`, `WEBSERVICE`. Known engine bug: entering `=LET()` or `=SWITCH()` with no arguments throws in the worker and stops all recalculation until reload; guard against it. Still to do: diff the declared names against Excel's full list, implement the gaps as custom functions, add Goal Seek, Data Tables, Scenario Manager, Remove Duplicates, Text to Columns, and export dynamic-array formulas so Excel spills them.
3. **Charts** — done (merged 2026-12-07): 17 chart families built on Apache ECharts in `src/charts/`, inserted from the ribbon's Insert tab or the cell context menu, edited in a side panel, live-updating, undoable. A chart is a Univer floating-DOM drawing whose `data` holds the `ChartSpec`, so it is saved inside the `.sheet` snapshot (`SHEET_DRAWING_PLUGIN` resource). The implementation is a lazy chunk (`src/charts/runtime.ts`); `window.__charts` is the controller in dev builds. Not built: sparklines, map/3-D/pivot charts, multi-area source ranges, per-series data-label controls, dark mode, chart export to `.xlsx`.
4. **Big data** — DuckDB-WASM for multi-million-row CSV/Parquet, pivot tables, `=SQL()`.
5. **AI** — Claude side panel with tool use (read/write ranges, formulas, charts, SQL), `=AI()`; changes shown for approval.
6. **Finance** — market data functions, formula auditing (precedents/dependents, hard-coded numbers), DCF/LBO/3-statement templates.
7. **Collaboration** — WebSocket mutation sync, presence, version history.

Out of scope: VBA macros, Power Query/Power Pivot, chart round-tripping into `.xlsx`.

## Verification

Formula correctness is checked against real Excel: `.xlsx` files store Excel's last-calculated value per formula cell, and the importer keeps it (`v` next to `f`), so a recalculation can be diffed against it.
