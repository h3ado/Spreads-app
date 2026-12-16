// Launches the desktop app headlessly enough to check it starts: the local server answers,
// the window loads the app with the grid, the preload bridge exists and Node does not.
// Needs a build first (`npm run build`). Exits non-zero on failure.
import { spawn } from 'node:child_process'
import { createRequire } from 'node:module'

import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'

const electron = createRequire(import.meta.url)('electron')
// A CSV on the command line, as Finder or a second launch would pass it; Save writes out.sheet next to it.
const dir = mkdtempSync(join(tmpdir(), 'sheet-smoke-'))
const csv = join(dir, 'smoke-input.csv')
const out = join(dir, 'smoke-output.sheet')
writeFileSync(csv, 'Name,Value\nA,1\nB,2\n')
// A separate profile, so the run never touches the user's recent files or autosaves.
const env = { ...process.env, SPREADSHEET_SMOKE: 'flow', SPREADSHEET_SMOKE_SAVE_PATH: out, SPREADSHEET_USER_DATA: join(dir, 'profile') }
// DESKTOP_SMOKE_APP=release/mac-arm64/Spreadsheet.app/Contents/MacOS/Spreadsheet checks the packaged app instead.
const packaged = process.env.DESKTOP_SMOKE_APP
const child = spawn(packaged || electron, packaged ? [csv] : ['.', csv], { env, stdio: ['ignore', 'pipe', 'inherit'] })
let output = ''
child.stdout.on('data', (chunk) => { output += chunk })
const timer = setTimeout(() => { child.kill(); fail('timed out') }, 60_000)

function fail(message) {
  console.error(`desktop smoke: FAILED — ${message}`)
  process.exit(1)
}

child.on('exit', () => {
  clearTimeout(timer)
  const line = output.split('\n').find((l) => l.startsWith('SMOKE '))
  if (!line) fail(`no report\n${output}`)
  const report = JSON.parse(line.slice(6))
  console.log(JSON.stringify(report, null, 2))
  const need = ['openFile', 'saveFile', 'saveFileAs', 'setDocumentState', 'onMenu', 'onOpenFile', 'onSaveRequest']
  if (!report.page?.bridge || need.some((k) => !report.page.bridge.includes(k))) fail('preload bridge missing')
  if (report.page.node) fail('Node is reachable from the page')
  if (report.serviceWorkers !== 0) fail(`the web app's service worker registered in the desktop app (${report.serviceWorkers})`)
  if (report.page.aiStatus !== 200) fail('the local server API did not answer')
  if (report.page.remoteFetch !== 'blocked') fail('the page could reach a remote site')
  if (!report.page.grid) fail('grid did not render')
  if (!report.page.url.startsWith('http://127.0.0.1:')) fail('window is not on the local server')
  if (report.prefs.contextIsolation !== true || report.prefs.nodeIntegration !== false || report.prefs.sandbox !== true) fail('unsafe web preferences')
  const flow = report.flow ?? {}
  if (flow.opened !== 'smoke-input' || flow.recent !== csv) fail('the command-line file was not opened and remembered')
  if (flow.dirtyAfterEdit !== true) fail('typing did not mark the window edited')
  if (flow.saved !== true || flow.afterSave?.dirty !== false || flow.afterSave?.path !== out || !(flow.afterSave?.size > 0) || flow.afterSave?.recent !== out) fail('save did not write the file')
  if (flow.dirtyBeforeRevert !== true || flow.afterRevert?.dirty !== false || flow.afterRevert?.path !== out) fail('revert to saved did not reload the file')
  if (!readFileSync(out, 'utf8').includes('42')) fail('the saved file does not hold the edit')
  rmSync(dir, { recursive: true, force: true })
  console.log('desktop smoke: OK')
})
