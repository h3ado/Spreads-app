# Start-up performance

How the app starts, what is loaded when, how start-up is measured, and the size budget that keeps it that
way. Recalculation speed is in [recalc-performance.md](recalc-performance.md).

## Results (Phase 4 Wave 1, 2026-12-12)

Production build (`npm run build && npm run serve`), cold load (fresh browser context: empty HTTP cache, no
service worker), Chromium 1217 on the development Mac (Apple silicon), median of 7 runs, measured back to back
on the same machine with `npm run test:perf`. "4× CPU" repeats the runs with Chromium's CPU throttling at 4×
(a slower laptop).

| | Before | After |
|---|---:|---:|
| Entry chunk (the first script the page runs) | 8.61 MB | 0.26 MB |
| JavaScript needed before the grid is editable (shell + grid chunks) | 8.61 MB (2.29 MB gzip) | 8.42 MB (2.17 MB gzip), 16 files |
| All JavaScript in `dist/` (main graph + worker builds) | 37.98 MB | 38.00 MB |
| Formula worker bundle | 3.41 MB | 3.41 MB |
| First contentful paint | 400 ms | 40 ms |
| Grid ready (workbook, canvas, cell editor focused) | 1,005 ms | 434 ms |
| **Grid editable** (a value typed into A1 has landed) | **1,138 ms** | **561 ms** |
| JS heap 3 s after editable (after GC) | 31.9 MB | 31.9 MB |
| JS heap with every chunk of the build loaded | 54.6 MB | 54.9 MB |
| 4× CPU: first contentful paint | 1,048 ms | 148 ms |
| 4× CPU: grid editable | 3,399 ms | 1,971 ms |
| 4× CPU: JS heap after editable / all code loaded | 31.7 / 54.5 MB | 32.0 / 54.9 MB |

Run-to-run spread is about ±40 ms (1×) and ±150 ms (4×); absolute times also drift a few percent between
sessions, so compare numbers taken back to back. The "all code loaded" heap is 0.3 MB (0.5 %) higher: a heap
snapshot comparison shows it is per-module records of the extra chunks (`SourceTextModuleInfoEntry`, scope
infos) and baseline-compiled code, not data the app keeps.

Where the time went before, from a CPU profile of the old build (1×): the page waited ~150 ms for the 8.6 MB
bundle to download and compile, ran it for ~250 ms (Univer's start-up and every feature's install), then sat
**idle for ~300 ms**, then mounted and drew the grid (~200 ms). The idle stretch is a fixed
`setTimeout(…, 300)` in Univer's desktop UI (below). After the changes the page is busy nearly all the time
until the grid is editable, almost all of it in Univer's own start-up and first render (engine-render, ui,
React, rxjs, the injector).

## How the app starts now

1. **App shell** (`src/main.tsx` → `src/app/App.tsx`, the entry chunk, ~0.26 MB): React and the app bar paint at
   once. The module starts two downloads as soon as it runs:
   - the **grid chunk** — `import('../univer/setup')`: Univer and every feature's install code (and the chunks it
     imports statically, which the browser fetches in parallel);
   - the **formula worker** — `startFormulaWorker()` (`src/univer/formula-worker.ts`): its 3.4 MB bundle downloads
     and boots in parallel instead of after the grid. Univer's RPC handshake is started by the UI thread
     (`ChannelClient` sends "announce yourself" when it is created), so a worker that is ready first loses nothing.
2. When the grid chunk arrives, `createSpreadsheet` starts Univer (taking over the early worker) and the blank
   workbook (or one asked for earlier) is created. Anything that needs the grid before then waits for it: a
   file the OS hands over at launch, Open, Save/Export (`engineStarted` in App.tsx); New queues its workbook.
3. **No 300 ms wait** (`src/univer/fast-mount.ts`): Univer 1.6.3's `DesktopUIController._bootstrapWorkbench`
   waits a fixed `setTimeout(…, 300)` after the workbench has rendered before it puts the canvas in the page and
   moves to the Rendered stage. That one timer (a 300 ms timer whose callback calls `getRenderAll`) is shortened
   to 0; `window.setTimeout` is restored at that call or after 10 s. `VITE_FAST_MOUNT=off` turns it off.
   **Re-check after upgrading Univer**: if the code changes, the shim simply stops matching (start-up gets 300 ms
   slower, nothing breaks).
4. After the grid is up and the page is idle, the **service worker** registers (`registerServiceWorkerWhenIdle`
   in `src/app/pwa.ts`), so its precache download never competes with start-up.

### What stays eager, and why

- **Univer core + the optional presets** (conditional formatting, data validation, drawing, filter, find &
  replace, hyperlinks, notes, sort, tables, thread comments) — see below.
- **Each feature's install** (`install*` in `src/*/index.ts`): commands, ribbon and context-menu entries,
  icons, shortcuts, and the plugin resources (`SHEET_*_PLUGIN`) — the command palette and the desktop menu bar
  are built from registered commands, and a resource must be registered before a workbook loads or saving
  drops it. Where a feature's controller must react to workbook events without any UI (dashboards and
  slicers, queries re-run after a connection refresh, scripts' custom functions, checks, links, data tools,
  print settings), that controller is eager too. That is ~1.1 MB of source before minification
  (~0.5 MB minified, ~6 % of the start-up JavaScript).
- **Formula functions** on the UI thread (`src/functions`): Univer registers them on both threads.

### What is lazy (loaded on first use or when a workbook needs it)

Already lazy before this wave: charts and ECharts, the data feature and DuckDB, objects, print/PDF (pdf-lib),
Solver (HiGHS), scripts' editor (Monaco), the AI panel and agent loop, xlsx/ods/SheetJS import and export,
the Query Editor, history panel, compare, finance templates, connections UI, data sheets' grid. Workbooks
that contain charts, objects, data tables or pivots load the matching chunk when they open (each feature's
eager part watches its resource).

Notebooks (Wave 5a, `src/notebook/`): only the store, the commands, the ribbon button, the sheet-bar tab and an
empty content-area host are eager; the page, the live evaluator, export and the AI draft call are the
`runtime.tsx` chunk, loaded when a notebook first opens. Nothing is evaluated while no notebook is showing.

Made lazy in this wave:

| Moved out of start-up | Loaded when |
|---|---|
| The whole grid (Univer + features) out of the entry chunk | at once, in parallel with the shell's first paint |
| Script workbook API `src/scripts/api.ts` (and the AI tools, audit engine and model map it shares) | the first script run |
| Query compiler and expression language (`src/query/compile.ts`, `expr.ts`) | the first query that compiles or reads a source |
| Collaboration sync client, Univer replica and transforms (`src/collab/client.ts`, `replica.ts`, `ot/*`) | opening or sharing a shared workbook |
| Workbook dialogs (palette, versions, templates, styles, protection, custom views) | the first dialog that opens |
| `readSpills` (engine-formula import) out of the shell | an xlsx/xlsm export |

### Univer's optional presets stay eager

Registering a plugin after start works in Univer 1.6.3: `PluginService.registerPlugin` for an already-started
unit type queues the plugin (`_flushType`) and runs it through the lifecycle stages it missed, and
`ResourceLoaderService` loads a late plugin's resources from the open workbook's snapshot. They are still
registered at start-up, because:

- they own ribbon buttons, context-menu entries and keys that must exist from the start (the command palette,
  the desktop menu bar, Ctrl/Cmd+F and +H, sort and filter, Insert Link); the shortcut layer
  (`src/workbook/shortcuts-install.ts`) only binds an Excel key where Univer has none at the Rendered stage, so
  registering presets later would change which keys bind to what;
- `workbook.save()` writes only the resources of registered plugins, so a workbook opened with conditional
  formats, validation, notes or comments and saved, autosaved or shared before its plugin loaded would lose
  them silently; collaboration also replays their mutations, which need the plugin registered;
- drawing, filter and tables are used by charts, objects, slicers, dashboards and connections at install;
- the measured upper bound is small: removing all ten optional presets entirely (features broken) saved
  ~100 ms at 1× on the old build, and loading them later would only move that work after the first frame.

## Measuring

```
npm run build                 # also prints the build stats and checks the budget
node scripts/build-stats.mjs --modules   # the biggest modules of the start-up chunks
npm run test:perf             # cold start of dist/, 5 runs, median (PERF_RUNS=7 for more)
PERF_CPU=4 npm run test:perf  # the same with the CPU slowed down 4×
npm run test:perf:large       # large models (see "Large models" below)
npm run test:perf:motion      # scrolling and drags on a big sheet (see "Smoother movement" below)
```

- `scripts/build-stats.mjs` is also a Vite plugin (`buildStats()` in vite.config.ts) that writes
  `dist/.vite/chunk-stats.json` on every production build: each chunk, its size, static and dynamic imports
  and the bytes each module contributes (not precached, not served to users unless asked for).
- `tests/e2e/perf.spec.ts` runs from its own Playwright config (`playwright.perf.config.ts`): it serves `dist/`
  with `server/index.mjs` on port 4391 (`PERF_PORT`), so the normal e2e suite keeps using the dev server. The
  page is opened with `?perf`, which makes the production build expose `window.__sheet` (otherwise only dev
  builds do). Results are printed and written to `test-results/perf/startup.json`
  (`startup-cpu4x.json` with `PERF_CPU=4`). `PERF_BUDGET_MS=1500` makes the test fail when the median
  time-to-editable is over that.

## Smoother movement (2026-12-21)

Scrolling, the selection, drags, and panels and dialogs. Measured with `npm run build && npm run
test:perf:motion` (`tests/e2e/perf/motion.spec.ts`, production build, port 4391 or `PERF_PORT`): a 20,000 ×
30 sheet of text, positive and negative numbers and 100,000 formulas, a colour scale and a highlight rule,
row 1 and column A frozen, Terminal theme (its green/red number interceptor runs for every numeric cell
drawn). A `requestAnimationFrame` loop and a long-task observer in the page record frame times
(`tests/e2e/perf/frames.ts`) while: one wheel event per frame (36 px down, a little sideways now and then)
for 3 s; dragging a selection's border to move C4:E8; dragging a column edge 160 px; dragging a just-inserted
column chart 300 × 200 px (mouse moves every 16 ms). Headless Chromium here runs rAF at 120 Hz, so a
frame is 8.3 ms and p95 16.7 ms means one frame in twenty took two. `PERF_CPU=4` slows the CPU 4×,
`MOTION_PROFILE=1` writes a CPU profile per measurement, `MOTION_ROWS` changes the sheet size. Results go to
`test-results/perf/motion*.json`.

Median of 3 runs each, before → after (p95 frame / longest frame / dropped frames / long tasks):

| | 1× CPU | 4× CPU |
|---|---|---|
| Wheel scrolling, 3 s | 16.7 / 33 / 42 / none → 16.7 / 25 / 24 / none | 100 / 200 / 118 / 15 (1.4 s) → 83 / 206 / 115 / 20 (1.8 s) |
| Move cells (border drag) | 9.2 / 25 / 2 / none → 9.9 / 27 / 2 / none | 9.4 / 33 / 27 / 1 (107 ms) → 10.1 / 10 / 0 / 1 (84 ms) |
| Resize a column | 9.1 / **192** / 29 / **1 (194 ms)** → 9.6 / 58 / 6 / none | 9.3 / 59 / 14 / 4 (390 ms) → 10.2 / 43 / 5 / 2 (262 ms) |
| Drag a chart | 9.2 / **192** / 24 / **1 (201 ms)** → 9.3 / 26 / 2 / none | 16.5 / 917 / 161 / 1 (890 ms) → 10.1 / 935 / 112 / 1 (909 ms) |

Start-up is unchanged: editable 601 → 601 ms (`npm run test:perf`, median of 5), start-up JS 8.94 MB.

What the profiles showed, and what changed:
- **Two whole-workbook jobs landing mid-gesture** were the long frames in the drags (and, when they hit
  one, in scrolling): the 30 s autosave (`workbook.save()` deep copy + JSON + IndexedDB, ~200 ms on this
  sheet) and the status bar's background accessibility check (every cell, ~200 ms, 1.5 s after any change).
  Both now wait through `whenStill()` (`src/app/motion.ts`) until the pointer is up and no wheel or drag
  happened for 300 ms, then run in an idle callback (at most 10 s late). Saving on hide/close and the check
  with the panel open are unchanged.
- **Grid overlays rewrote themselves every scroll frame.** The four SVG layers over the grid (error flags,
  check markers, collaborators, cell history; `src/audit/overlay.ts`) set style, viewBox and markup and read
  the canvas box after writing, a forced layout per layer per frame, and every rewrite woke two
  MutationObservers on the body (the accessibility labeller ran a full labelling pass each frame; the
  menu/dialog guard ran a document query). Layers now read once and write only what changed; both observers
  ignore changes that add no HTML element. App code during 3 s of scrolling (dev profile): about 280 ms →
  160 ms, most of what is left being the error flags' own drawing.
- **Hover hit-testing during drags**: the overlay measured the canvas on every mousemove; while a chart is
  dragged Univer moves its box with left/top, so each move forced a layout. Skipped while the pointer drags.
- Terminal's number interceptor tests the value before it looks up the cell's style.
- **What is left is Univer's own drawing.** At 4× CPU scrolling is bound by Univer's sheet render (text per
  cell in the newly exposed strip, then copying its cached viewports with `drawImage`); its render plugin
  has no options to tune (`IUniverEngineRenderConfig` is empty), so nothing was changed there. Dragging a
  chart re-renders the scene on every move in Univer. The 4× chart-drag long task (~0.9 s) is the new
  chart's first draw (ECharts) spilling into the drag: with `MOTION_CHART_SETTLE=4000` it is gone (0 long
  tasks, longest frame 42 ms).

Animations (all off with Settings › Animations off or the system's reduced motion, i.e. `data-reduce-motion`
on `<html>`, whose app.css rule zeroes every animation and transition; the selection glide checks the same
attribute and the phone layout):
- **Selection glide** (`src/univer/glide.ts` rules and curve, `src/univer/selection-glide.ts` Univer glue):
  Univer 1.6.3's `SelectionControl` can already draw an animated range; two prototype patches make it glide
  for 120 ms, ease-out cubic, retargeting from where it is drawn. It jumps for held keys, moves < 40 ms apart,
  moves over 25 rows/columns, drags, sheet switches and zoom/resize-only changes.
- **Panels and dialogs** (`app.css`, `src/app/motion.ts`): 140 ms, transform and opacity only. A closed one
  leaves a lifeless copy (`exitGhost`) that plays the way out while focus returns at once.

## Large models (Phase 7 wave T, 2026-12-16)

`npm run build && npm run test:perf:large` (`tests/e2e/perf-large.spec.ts`, same config and server as
`test:perf`, chosen with `PERF_MATCH`; opt-in, so the default `test:perf` stays a start-up check). The page is
opened with `?perf`, which in a production build also installs the `window.__finance`, `__risk`, `__bank`,
`__query`, `__circularity`, `__scenarios`, `__timeline` and `__dataReady` handles (`src/app/test-hooks.ts`;
dev builds always have them). `__finance.buildThreeStatement(overrides)` builds a model without the dialog.
Times are wall clock on this MacBook (Apple silicon, CPU not throttled), production build, one worker;
printed and written to `test-results/perf/large-models.json`. Budgets in the spec are several times these.

| Scenario | Measured | Budget |
|---|---|---|
| a) Three-statement model, 120 monthly periods (12 actual), 8,959 formula cells: build (one undo step) until calculated | 0.68–0.89 s | 30 s |
| a) Full recalculation after changing the first forecast month's revenue growth (every later month moves; balance and cash checks stay 0) | 0.19–0.21 s | 10 s |
| a) Check Model (integrity, all rules, in the formula worker) | 64–85 ms (worker 59–77 ms) | 10 s |
| b) 100,000-row bank CSV (4.8 MB): read + layout detection in the dialog | 0.45 s | — |
| b) Import to the categorised table (raw data table + query with 8 steps, loaded into DuckDB since > 50k rows) | 2.0 s | 60 s |
| b) Add 10 category rules and re-categorise all rows | 1.0–1.1 s | 60 s |
| b) Duplicate review over 100k rows (2,558 groups) | 0.5–0.7 s | 30 s |
| b) JS heap of the page after GC, before → after (DuckDB's own worker memory not included) | 30 → 35 MB | +600 MB |
| c) Monte Carlo, 10,000 trials, 2 inputs, net income of month 120 | 60–64 s (157–166 trials/s) | 300 s |
| c) Main-thread long tasks during the run / longest gap between frames / a cell write during the run | 0 / 11 ms / 4 ms | none > 200 ms |
| d) Interest on the average balance, 120 periods (240 cells in the loop): first calculation | 0.21 s, 4 iterations | 20 s |
| d) Recalculation after a rate change | 51–59 ms, 4 iterations | 20 s |

Findings:

- No main-thread hotspot: the Monte Carlo run stays in the formula worker in batches and the grid keeps
  answering (no long task at all). Its cost is the engine evaluating the ~9,000 formulas that feed month 120's
  net income for every trial (≈ 1.5 M formula evaluations a second, the same per-formula rate as the loan
  template's ~200 trials/s); it scales with the model's size, not quadratically. Faster trials would need a
  compiled evaluator instead of Univer's interpreter.
- The measurement did expose a correctness bug: on a monthly model Check Model listed 110 false
  `totals-tie` errors ("Cash on the balance sheet differs from the cash flow's Ending cash at CF!C26"), because
  the statement sheets' period header is the fiscal year, repeated over twelve months, and every month was
  matched with the first month of its year on the other sheet. Header keys now count repeats
  (`2020`, `2020#2`, …; `distinctKeys` in `src/finance/integrity/structure.ts`), so sheets laid out alike match
  month for month. 110 findings → 0; tests in `tests/finance/integrity.test.ts` and the monthly case in
  `tests/finance/three-statement.test.ts`.

## Desktop app (packed Spreads.app, 2026-12-16)

Measured by `npm run desktop:packed-smoke` (run E of `scripts/packed-smoke.mjs`, part of
`npm run release:mac`) on an Apple M3 Pro with 18 GB, macOS 26, the arm64 build of Spreads 0.1.0
(Electron 45.6.1). Each launch is the packed app copied outside the project, started from `/` with a
fresh temporary `--user-data-dir` (so the first-run work — choosing the server port, creating the
profile — is included) and smoke-run storage; macOS's file cache is warm (the same build ran just
before), so a launch right after a reboot will be slower.

| Measure | Median of 3 | Runs |
|---|---:|---|
| Cold start: launch → the window's grid canvas is drawn (server started, page loaded from it) | 0.78 s | 0.78 / 0.85 / 0.78 s |
| Same, the copy installed by `npm run install:mac --target <tmp>` | 0.85 s | 0.85 / 0.93 / 0.83 s |
| Memory 5 s after the grid: RSS of every process of the app | 833 MB | 832 / 834 / 833 MB |

Memory by process (one run): renderer (the workbook page) 395 MB, main 168 MB, local server
(utility process) 114 MB, GPU 101 MB, network service 56 MB. RSS counts shared pages in each process,
so the total overstates what the app takes from the system; Activity Monitor's "Memory" column will be
lower. Each extra workbook window adds a renderer.

## Size budget

`npm run build` runs `node scripts/build-stats.mjs`, which fails the build when:

| Budget | Limit | Now |
|---|---:|---:|
| Entry chunk (`index-*.js`, the app shell) | 3 MB | 0.26 MB |
| Start-up JavaScript: entry + grid chunk (the one holding `src/univer/setup.ts`) + their static imports | 9 MB | 8.42 MB |
| Formula worker (`worker-*.js`) | 4 MB | 3.41 MB |

When a feature grows the start-up JavaScript, move its implementation behind `import()` (the `runtime.ts` +
eager `index.ts` pattern of `src/objects`, `src/charts`, `src/data`; `lazy()` components for panels and
dialogs), keep commands, menus and resources eager, and only then raise a limit.

## Offline (PWA)

`vite.config.ts` precaches every file up to 5 MB plus, whatever their size, every start-up chunk and the
formula worker (read from the build stats by `startupFiles()`), so the app starts offline. Larger lazily
loaded files — DuckDB and HiGHS WebAssembly, Monaco's TypeScript worker, the DuckDB extensions — are cached
on first use by the `large-assets` runtime cache. `/api/*` is never cached.
