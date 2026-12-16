# Testing

- `npm test`: Vitest unit tests (`tests/**/*.test.ts`), headless in Node.
- `npm run test:e2e`: end-to-end UI tests with Playwright (`tests/e2e/**/*.spec.ts`) in a real browser against the dev server.
- `npm run test:perf`: cold start-up timing of the production build (`tests/e2e/perf.spec.ts`, its own config `playwright.perf.config.ts`, serves `dist/` with `server/index.mjs`; run `npm run build` first). Not part of `test:e2e`. See [performance.md](performance.md).

## End-to-end tests

### Running

```
npm run test:e2e                       # everything (about 2–3 minutes with 4 workers)
npm run test:e2e -- --project=flows    # only the core flows and screenshots
npm run test:e2e -- --project=smoke-light --project=smoke-dark
npm run test:e2e -- flows/pivot        # one file (any part of its path)
npm run test:e2e -- --headed --workers=1 flows/chart   # watch it
npx playwright show-report             # the HTML report of the last run (playwright-report/)
npx playwright show-trace test-results/<test>/trace.zip   # step-by-step trace of a failure
```

Playwright starts its own dev server (`vite --port 5310 --bypass-lock`; change with `E2E_PORT`) with:

- `AI_FAKE=1`: the assistant answers from the scripted stand-in (`server/fake.mjs`, `server/fake-actions.mjs`), no credentials needed;
- `MARKET_FAKE=1` + `MARKET_PROVIDER=fake`: generated market data;
- `COLLAB_DATA_DIR` set to a new temporary folder, so shared workbooks and guest accounts never touch `.collab-data/`.

The first run after `npm install` (or with `node_modules/.vite` deleted) no longer fails: `optimizeDeps.entries` in vite.config.ts makes the dev server scan every source file, workers and lazily imported modules included, before it serves the page, so it never discovers a dependency later and re-optimises (which used to reload the page mid-test with Univer `setConfig` errors). Checked twice by deleting `node_modules/.vite` and running the whole suite (43/43).

If the Mac goes to sleep during a run (idle or maintenance sleep) every browser and the dev server freeze, and the tests that were running time out after several minutes. For unattended runs keep it awake: `caffeinate -i npm run test:e2e`.

Every test fails if the page logs a console error, throws an uncaught exception, or makes a request to any host other than localhost/127.0.0.1 (the request is blocked and reported). `E2E_WORKERS` sets the number of parallel workers (default 4).

### Browser

`@playwright/test` is pinned to 1.59.1, whose Chromium is revision 1217 (`chromium-1217` and `chromium_headless_shell-1217` in `~/Library/Caches/ms-playwright`). The npm script sets `PLAYWRIGHT_SKIP_BROWSER_DOWNLOAD=1`; the project never downloads browsers. On a machine without that cached build, either install it once yourself (`npx playwright install chromium`, about 150 MB) or run against the installed Google Chrome by adding `channel: 'chrome'` to the projects in `playwright.config.ts`.

### What is covered

- `smoke.spec.ts` (projects `smoke-light` and `smoke-dark`, the dark one switches View › Appearance › Dark first): one test per ribbon tab. With a small table selected it clicks every enabled control, opens every dropdown, and chooses every dropdown item that opens a dialog (label ending in "…", plus a few panel items); each dialog or side panel must show a title and close with Esc, or with its Cancel/Close button (those are listed in the test's `closed-with-button.txt` attachment). `SKIPPED` at the top of the file lists the controls that are deliberately not clicked, with the reason. Each test attaches `controls.txt`: what every control did.
- `flows/`: one spec per core flow: values and formulas, undo/redo, copy/paste, insert/delete rows, sort and filter, conditional formatting, chart, pivot, Save As `.sheet` and reopen, `.xlsx` export and re-import, Find & Replace, command palette, dashboard template + slicer + dashboard mode, Flash Fill preview + Ctrl/Cmd+E, AI build-a-model (Apply all, one undo), Query Editor (Trim step, Close & Load), Monte Carlo on the DCF template (500 trials), and collaboration (two users on `localhost` and `127.0.0.1` editing one workbook; a view link refusing edits).
- `visual.spec.ts`: screenshot comparisons of the empty grid (light and dark), a column chart, and the sales dashboard in dashboard mode.

### Screenshot baselines

Baselines are in `tests/e2e/__screenshots__/`, one per platform (`-darwin.png`; a Linux run needs its own `-linux.png` files). The comparison allows 2% of the pixels to differ (per-pixel threshold 0.25), which absorbs anti-aliasing noise but not a moved panel or a changed colour. After an intended visual change:

```
npm run test:e2e -- visual --update-snapshots
```

Look at the new images (and the diff images Playwright writes to `test-results/` on a failure) before committing them.

### Writing tests

- Use the fixtures in `tests/e2e/fixtures.ts`: the `app` fixture opens the app with the browser's file pickers removed, so Open/Save As/Export use the app's own `<input type=file>` and download fallbacks (drive them with `page.waitForEvent('filechooser' | 'download')`).
- Read results through the dev-build facade (`window.__sheet`) with `expectCell`/`cellValues`, which poll: formulas calculate in a worker. Avoid fixed sleeps.
- Type through the grid with `typeInCell`/`typeRows`; set up data that is not the subject of the test with `setValues`.
- App shortcuts are pressed with `Control` (the test browser identifies as Windows); the browser's own paste is `ControlOrMeta+V`. The app's extra Excel shortcuts are bound about 3 s after the grid renders: call `waitForShortcuts(page)` before pressing one of them.
- Univer's toasts sit over the ribbon tabs; the fixture lets clicks pass through them.
- Two users: `openUser(browser, 'http://127.0.0.1:5310', path)` gives a second context on the other origin (different cookies), with the same network guard.

## Offline (service worker) tests

`npm run build && npm run test:offline` runs `tests/e2e/offline.spec.ts` against the production
build (playwright.perf.config.ts; the dev server has no service worker). The first test starts
its own production server, visits once, waits until the worker has precached the shell and
warmed the rest of the app's code, then stops the server and sets the page offline (Playwright's
offline emulation does not cover the worker's own requests, so a stopped server is what makes
it real); the app must load, take edits, recover the autosave, save a file and open it again;
`/api/*` must never come from the worker or a cache. The second rewrites `dist/sw.js` with
another version string (and restores it) to check the "Update available — Reload" flow.
