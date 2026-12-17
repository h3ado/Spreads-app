// Launches the desktop app headlessly enough to check it starts: the local server answers,
// the window loads the app with the grid, the preload bridge exists and Node does not.
// Two launches share one throwaway profile:
// 1. first run (SPREADSHEET_SMOKE=first-run, no file): the welcome sheet, Dock menu, About,
//    Help pages, links to the (stubbed) default browser, window state written, closing the last
//    window keeps the app until a Dock click;
// 2. the file flow (SPREADSHEET_SMOKE=flow, a CSV on the command line): open, edit, save, revert,
//    Settings round trip; the welcome sheet is not shown again and the window comes back where
//    run 1 left it.
// Needs a build first (`npm run build`). Exits non-zero on failure.
import { spawn } from 'node:child_process'
import { createRequire } from 'node:module'

import { mkdtempSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { smokeProblems, smokeReport } from './lib/desktop-smoke-report.mjs'

const electron = createRequire(import.meta.url)('electron')
// A CSV on the command line, as Finder or a second launch would pass it; Save writes out.sheet next to it.
const dir = mkdtempSync(join(tmpdir(), 'sheet-smoke-'))
const csv = join(dir, 'smoke-input.csv')
const out = join(dir, 'smoke-output.sheet')
writeFileSync(csv, 'Name,Value\nA,1\nB,2\n')
// A separate profile, so the run never touches the user's recent files or autosaves.
const profile = join(dir, 'profile')
// DESKTOP_SMOKE_APP=release/mac-arm64/Spreads.app/Contents/MacOS/Spreads checks the packaged app instead
// (`npm run desktop:packed-smoke` does more: scripts/packed-smoke.mjs).
const packaged = process.env.DESKTOP_SMOKE_APP

function fail(message) {
  console.error(`desktop smoke: FAILED — ${message}`)
  process.exit(1)
}

/** Runs the app once with `mode` and resolves with its stdout. @param {string} mode @param {string[]} files @param {number} ms */
function launch(mode, files, ms) {
  const env = { ...process.env, SPREADSHEET_SMOKE: mode, SPREADSHEET_SMOKE_SAVE_PATH: out, SPREADSHEET_USER_DATA: profile }
  const child = spawn(packaged || electron, packaged ? files : ['.', ...files], { env, stdio: ['ignore', 'pipe', 'inherit'] })
  let output = ''
  child.stdout.on('data', (chunk) => { output += chunk })
  return new Promise((resolve) => {
    const timer = setTimeout(() => { child.kill(); fail(`${mode}: timed out\n${output.split('\n').slice(-40).join('\n')}`) }, ms)
    child.on('exit', () => {
      clearTimeout(timer)
      resolve(output)
    })
  })
}

// ---------------------------------------------------------------------------------------------
// Run 1: first launch of a fresh profile
// ---------------------------------------------------------------------------------------------

const firstOutput = await launch('first-run', [], 120_000)
const firstLine = firstOutput.split('\n').find((l) => l.startsWith('SMOKE_FIRST_RUN '))
if (!firstLine) fail(`first run: no report\n${firstOutput}`)
const first = JSON.parse(firstLine.slice('SMOKE_FIRST_RUN '.length))
console.log(JSON.stringify({ firstRun: first }, null, 2))
{
  const problems = []
  const isMac = process.platform === 'darwin'
  if (first.error) problems.push(`error: ${first.error}`)
  if (first.welcomeShown !== true) problems.push('the welcome sheet did not show on the first launch')
  if (JSON.stringify(first.welcome?.choices) !== JSON.stringify(['New workbook', 'Open…', 'New from Template…', 'Set up AI & market data'])) problems.push(`welcome choices: ${JSON.stringify(first.welcome?.choices)}`)
  if (first.welcome?.focus !== 'New workbook') problems.push('the welcome sheet did not focus its first choice')
  if (first.welcome?.checkbox !== false || first.welcome?.file?.seen !== true) problems.push('welcome.json was not written as seen (Show this at start off)')
  // A development run can never be the default app; the packed app plans lsregister + Launch Services for .sheet only.
  const plan = first.defaultApp ?? {}
  if (packaged) {
    if (plan.ok !== true || !/lsregister$/.test(plan.commands?.[0]?.file ?? '') || !/osascript$/.test(plan.commands?.[1]?.file ?? '')) problems.push(`default app plan: ${JSON.stringify(plan)}`)
    if (!/"sheet"/.test(plan.commands?.[1]?.args?.join(' ') ?? '') || /xlsx|csv/.test(JSON.stringify(plan))) problems.push('the default-app plan is not limited to .sheet')
  } else if (isMac && (plan.ok !== false || !/development run/.test(plan.reason ?? ''))) problems.push(`default app (dev run): ${JSON.stringify(plan)}`)
  if (!first.defaultAppShown) problems.push('the welcome sheet did not show the default-app answer')
  if (first.settingsOpened !== true) problems.push('"Set up AI & market data" did not open Settings')
  if (first.welcomeClosed !== true) problems.push('Close did not close the welcome sheet')
  if (first.shortcuts !== true) problems.push('Help › Keyboard Shortcuts did not open the shortcuts list')
  if (isMac && JSON.stringify(first.dockMenu?.slice(0, 1)) !== JSON.stringify(['New Window'])) problems.push(`Dock menu: ${JSON.stringify(first.dockMenu)}`)
  for (const item of ['Spreads Help', 'Keyboard Shortcuts', 'Open-Source Licences…', 'About Spreads']) if (!first.helpMenu?.includes(item)) problems.push(`Help menu lacks ${item}`)
  if (first.fullScreenItem?.role !== 'togglefullscreen' || first.fullScreenItem?.fullScreenable !== true) problems.push('native full screen is not available')
  if (first.about?.applicationName !== 'Spreads' || first.about?.copyright !== 'Personal use' || !/^(dev build|build [0-9a-f]{7,12})/.test(first.about?.version ?? '') || !/Open-Source Licences/.test(first.about?.credits ?? '')) problems.push(`About options: ${JSON.stringify(first.about)}`)
  if (first.help?.url !== 'electron/help/help.html' || first.help?.title !== 'Spreads Help') problems.push(`help page: ${JSON.stringify(first.help)}`)
  if (first.help?.prefs?.contextIsolation !== true || first.help?.prefs?.nodeIntegration !== false || first.help?.prefs?.sandbox !== true || first.help?.prefs?.preload) problems.push('the help window is not a sandboxed page without a preload')
  if (first.help?.network !== 'blocked') problems.push('the help page can reach the network')
  if (first.helpAfterExternal !== 'electron/help/help.html') problems.push('an external link navigated the help window')
  if (first.licenses?.url !== 'electron/help/licenses.html' || !(first.licenses?.rows > 50)) problems.push(`licences page: ${JSON.stringify(first.licenses)}`)
  for (const url of ['https://univer.ai/', 'https://example.com/from-window-open', 'https://example.org/from-navigation']) if (!first.external?.includes(url)) problems.push(`${url} did not go to the default browser`)
  if (first.stayedOnApp !== true) problems.push('a link navigated the workbook window away from the app')
  const savedBounds = first.windowStateFile?.windows?.[0]
  if (!savedBounds || savedBounds.width !== 1000 || savedBounds.height !== 700) problems.push(`window-state.json: ${JSON.stringify(first.windowStateFile)}`)
  if (isMac && (first.afterLastClose?.windows !== 0 || first.afterLastClose?.quitting !== false)) problems.push('closing the last window quit the app on macOS')
  if (first.afterActivate?.windows !== 1 || first.afterActivate?.welcome !== false) problems.push('a Dock click (activate) did not open one window without the welcome sheet')
  if (JSON.stringify(first.afterActivate?.bounds) !== JSON.stringify(first.boundsSet)) problems.push('the reopened window did not take the closed window\'s place')
  if (first.errors?.length) problems.push(`console errors: ${first.errors.join(' | ')}`)
  if (problems.length) fail(`first run: ${problems.join('; ')}`)
}

// ---------------------------------------------------------------------------------------------
// Run 2: the file flow, same profile
// ---------------------------------------------------------------------------------------------

// The file round trip and the Settings round trip (two server restarts) take about a minute.
const output = await launch('flow', [csv], 150_000)
const report = smokeReport(output)
if (!report) fail(`no report\n${output}`)
console.log(JSON.stringify(report, null, 2))
const problems = smokeProblems(report, { csv, out })
if (problems.length) fail(problems.join('; '))
// The second launch: no welcome sheet, and the window where run 1 left it.
if (report.welcomeShown !== false) fail('the welcome sheet showed again on the second launch')
// Run 1 moved its last window just before quitting: the quit wrote that place.
const saved = first.finalBounds ?? {}
const start = report.startBounds ?? {}
if (start.x !== saved.x || start.y !== saved.y || start.width !== saved.width || start.height !== saved.height) fail(`the window did not come back where it was: left ${JSON.stringify(saved)}, opened ${JSON.stringify(start)}`)
// Spreads › Settings… with a fake safeStorage (main.cjs never uses the Keychain in smoke runs).
const st = report.settingsFlow ?? {}
if (st.error) fail(`settings: ${st.error}`)
if (st.menu?.label !== 'Settings…' || st.menu?.accelerator !== 'CmdOrCtrl+,') fail('Settings… (⌘,) is not in the app menu')
if (st.window?.url !== 'file' || st.window?.prefs?.contextIsolation !== true || st.window?.prefs?.nodeIntegration !== false || st.window?.prefs?.sandbox !== true) fail('the Settings window is not a sandboxed local page')
if (JSON.stringify(st.window?.bridge) !== JSON.stringify(['clear', 'get', 'makeDefault', 'set', 'test']) || st.window?.node !== false) fail('the Settings bridge is not the minimal API')
if (!String(st.window?.csp ?? '').startsWith("default-src 'none'") || st.window?.network !== 'blocked') fail('the Settings page can reach the network')
if (st.workbookRefused?.ok !== false) fail('the settings channels answered the workbook page')
if (st.savedShown !== true || st.fieldCleared !== true) fail('saving a key did not show "Saved in Keychain" and clear the field')
if (st.configuredAfterSave !== true || st.getSource !== 'settings') fail('the server did not pick up the key from Settings')
if (!(st.pageRestarts >= 1)) fail('the workbook page was not told the server restarted')
if (!st.secretsFile?.exists || st.secretsFile.plain || st.secretsFile.mode !== '600') fail('secrets.json is missing, holds plain text, or is not mode 600')
if (st.getLeaks !== false || st.pageLeaks !== false || (st.pageBridge ?? ['?']).length) fail('a secret reached a renderer')
if (st.removedShown !== true || st.configuredAfterRemove !== st.configuredBefore || st.secretsAfterRemove?.aiKey !== undefined) fail('removing the key did not take effect')
rmSync(dir, { recursive: true, force: true })
console.log('desktop smoke: OK')
