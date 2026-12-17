# Plan: Spreads as a standalone Mac app

Decided with the user on 2026-12-16:
- **Audience:** just the user. The app is unsigned (ad-hoc), with no Apple Developer account. The first launch needs right-click › Open.
- **Keys:** kept in the macOS Keychain and entered in a native Settings window of the desktop shell. They never go into the web page.
- **Updates:** manual rebuild with one command. There is no update server.

## Where it stands today
- **Shell:** an Electron shell (`electron/`) runs the app's own Node server (`server/index.mjs`) in a utility process on 127.0.0.1. Its port is fixed per install (userData/server.json), so the page's storage stays put.
- **Already handled:**
  - single instance, macOS `open-file`, recent files;
  - a quit guard for unsaved work;
  - backups;
  - file associations in `package.json`.
- **Build (S1 done 2026-12-16):** `npm run desktop:pack` stages only what runs (`scripts/desktop-stage.mjs` → `.desktop-stage/`), packs an asar app with the local Electron, ad-hoc signs it and writes `release/mac-arm64/Spreads.app` (~376 MB) plus a zip (ditto) and a plain DMG (hdiutil). Checks: `node scripts/packed-deps-check.mjs`, `npm run desktop:packed-smoke`, `node scripts/ai-check-dist.mjs --packed`.
- **Keys:** the server reads keys from the repo's `.env.local`. The shell also reads `userData/.env.local` (`electron/server.cjs`).
- **Data folder:** since the rename, the old `~/Library/Application Support/Spreadsheet` folder is kept when it exists.

## Steps

### S1: self-contained package
- **Packaging:** turn on `asar`, with `asarUnpack` for files that must be real paths:
  - `.wasm` (DuckDB, HiGHS);
  - DuckDB extensions;
  - the worker files;
  - any `.node` binaries.
- **Contents:** include only what the server needs at run time (`ws`, `pg`, `@anthropic-ai/sdk`, `@xmldom/xmldom` and their dependencies) plus `dist/`.
  - Check the list automatically with a script that requires every server import from inside the packed app.
  - Drop dev-only files: tests, source maps, Vite plugin, `vite-plugin-pwa`.
- **Target:** `dmg` + `zip` for arm64; universal is optional.
  - Ad-hoc signature (`identity: "-"`), so macOS treats it as one consistent app; there is still no notarisation.
- **No repo paths at run time:** the server must work with the repo absent.
  - Audit `process.cwd()` and `__dirname` uses and any path to the project folder.
  - Read everything from the app bundle or from userData.
- **Size budget for the packed app:** report it, aiming for at most about 400 MB unpacked, and trim locales Electron doesn't need.

### S2: settings and Keychain
- **Spreads › Settings… (⌘,):** a native window run by the shell, which is a separate small local page with its own CSP and no access to workbooks. It has fields for:
  - Claude sign-in status, plus a "Use API key instead" field;
  - market data provider + key;
  - `SEC_USER_AGENT`;
  - collaboration relay URL, plus LAN on/off.
- **Storage:** values are saved with Electron `safeStorage` (Keychain-backed) in userData as encrypted blobs. They are passed to the server utility process as environment variables only.
  - They are never sent over IPC to the workbook page, never logged, and never put in crash reports.
- **The page** sees only "configured / not configured", as today.
- **Claude sign-in:** `ant auth login` credentials still work, because the SDK finds them itself. Settings shows which credential is in use and offers "Sign in…", which opens the terminal command instructions.
- **Migration:** on first launch, offer to import keys from the repo's or userData's `.env.local` into the Keychain once, then rename that file `.env.local.imported`. This needs the user's yes.
- **Tests:**
  - encryption round trip with a fake safeStorage;
  - no key ever reaches the renderer: assert that the preload exposes nothing and the IPC channel list holds nothing secret;
  - logs are scrubbed.

### S3: first-run and Mac polish
- **First launch:**
  - welcome sheet: new workbook, open file, templates, and a link to Settings for AI and market data;
  - offer to make Spreads the default app for `.sheet`.
  - `.xlsx` and `.csv` get "Open With" only, never forced.
- **App icon:** a final `.icns` from `scripts/desktop-icon.mjs`, with the "Spreads" mark. Also the Dock menu (New Window, recent files) and the About panel (version, licences of open-source parts).
- **Behaviour on Mac:**
  - window state restore;
  - native full screen;
  - Quick Look thumbnails for `.sheet` (optional);
  - Services/Share menu for exporting PDF.
- **Help:** Help › Keyboard Shortcuts and a local Help page. It never opens remote content in-app; external links go to the default browser.

### S4: one-command release
**Done 2026-12-16.** `npm run release:mac` (`scripts/release-mac.mjs`, helpers in `scripts/lib/release.mjs`) runs typecheck → Vitest (`--maxWorkers=2`) → `vite build` → `desktop-smoke` → `desktop-pack` → `packed-deps-check` → `packed-smoke` → `ai-check-dist --packed`, stopping at the first failure, then writes `release/SHA256SUMS.txt`, `release/CHANGES.md` (git log since the last `v*` tag, else the last 50 commits) and `release/CHECKLIST.txt`. `--bump patch|minor` edits only the version line of `package.json`; `--skip-tests` skips typecheck, Vitest and both smokes with a loud warning. It never commits or tags; it prints `git tag -a v<version> …`. The build stamp `build-info.json` = `{ version, commit, date, dirty }` sits at the root of `app.asar` (written by `scripts/desktop-stage.mjs`; `commit` is the short hash or null, `date` ISO-8601 UTC, `dirty` true when tracked or new files were uncommitted). `npm run install:mac [-- --target <dir>] [-- --app <path.app>]` (`scripts/install-mac.mjs`) refuses while `<target>/Spreads.app/Contents/MacOS/Spreads` runs (pgrep), copies with `ditto` to a hidden temporary name, renames the old copy `Spreads (previous).app`, renames the new one in, deletes the previous only then (and puts it back on failure), clears `com.apple.quarantine` on the installed copy only, never touches userData, and prints the right-click › Open note. The "newer build in /Applications" decision is `electron/newer-build.cjs` (reads both apps' `build-info.json`, no network); **not wired into `electron/main.cjs` yet** (follow-up after S3, comment in the file shows the two lines).

- **`npm run release:mac`:**
  - typecheck;
  - unit tests;
  - build;
  - `desktop:smoke` against the **packed** app;
  - pack the DMG;
  - write `release/Spreads-<version>.dmg` + SHA-256 + a short changelog generated from git log.
- **Version:** from `package.json`, bumped by the command; the About panel shows the version and git commit.
- **Install script:**
  - `scripts/install-mac.mjs` copies the app to `/Applications`, replacing the old one;
  - it checks the app isn't running first, and keeps userData;
  - it runs only when the user asks.
- **Updates:** the "update" is re-running the command. The app shows "A newer build is in /Applications" only if the copy you launch is older; there is no network check.

### S5: packed-app tests
**Done 2026-12-16.** `scripts/packed-smoke.mjs` runs A (file flow), B (CDP: reopen, formulas, SQL, HiGHS, network, service worker), C (`.env.local` import answered by the smoke hook, then Settings from the menu: page from `app.asar`, Remove / Save / Remove with the server's AI status following, nothing visible to the workbook page or in the app's output), D (data folder in a temporary appData: `--user-data-dir` beats a legacy `Spreadsheet` folder; without it the legacy folder is used), E (cold start ×3 and memory, recorded in `docs/performance.md` › Desktop app). Every launch uses `SPREADSHEET_SMOKE` (fake safeStorage). Smoke-only hooks in `electron/main.cjs`: `SPREADSHEET_SMOKE=driven`, `SPREADSHEET_SMOKE_IMPORT=import|later|never`, `SPREADSHEET_SMOKE_APPDATA=<dir>`. The data-folder rule is `electron/data-folder.cjs` (`tests/desktop/data-folder.test.ts`).

- **`scripts/packed-smoke.mjs`:** launches `release/mac-arm64/Spreads.app` with a temp userData and checks:
  - the server starts;
  - the page loads from the bundle;
  - a formula calculates;
  - a file saves and reopens;
  - DuckDB and HiGHS WASM load from the asar-unpacked paths;
  - the Settings window opens;
  - no request leaves 127.0.0.1;
  - the old data folder is kept.
- **Cold start time** of the packed app, recorded in `docs/performance.md`.
- **Manual checklist** for the user (`release/CHECKLIST.txt`):
  - first open with right-click › Open;
  - double-click a `.sheet` in Finder;
  - Keychain prompt wording;
  - quit with unsaved work.

### S6: optional, later
- **Universal or x64 build** for Intel Macs.
- **Windows/Linux** with electron-builder: NSIS / AppImage.
- **Signing, notarisation and auto-update** if the audience grows. This needs an Apple Developer ID; `electron-updater` with GitHub Releases would then work.

## Order
1. S1 and S2 in parallel: two builders, in different files. S1 touches packaging/`server` paths; S2 touches `electron/` settings and `server/env`.
2. Then S3.
3. Then S4 and S5 together.
4. A final hand test of the installed app, with the user's OK to control it.

## Needs the user
- OK to control the installed app for the hand test.
- Trying the first right-click › Open and the Keychain prompt themselves.
- Entering keys in Settings themselves (I never see or type them).
