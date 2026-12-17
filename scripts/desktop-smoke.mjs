// Launches the desktop app headlessly enough to check it starts: the local server answers,
// the window loads the app with the grid, the preload bridge exists and Node does not.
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
const env = { ...process.env, SPREADSHEET_SMOKE: 'flow', SPREADSHEET_SMOKE_SAVE_PATH: out, SPREADSHEET_USER_DATA: join(dir, 'profile') }
// DESKTOP_SMOKE_APP=release/mac-arm64/Spreads.app/Contents/MacOS/Spreads checks the packaged app instead
// (`npm run desktop:packed-smoke` does more: scripts/packed-smoke.mjs).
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
  const report = smokeReport(output)
  if (!report) fail(`no report\n${output}`)
  console.log(JSON.stringify(report, null, 2))
  const problems = smokeProblems(report, { csv, out })
  if (problems.length) fail(problems.join('; '))
  rmSync(dir, { recursive: true, force: true })
  console.log('desktop smoke: OK')
})
