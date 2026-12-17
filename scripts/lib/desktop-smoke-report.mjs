// The checks on the `SMOKE {...}` line the desktop app prints with SPREADSHEET_SMOKE=flow
// (electron/main.cjs runSmokeCheck), shared by scripts/desktop-smoke.mjs and
// scripts/packed-smoke.mjs.
import { readFileSync } from 'node:fs'

/**
 * The parsed report from the app's output, or null.
 * @param {string} output
 */
export function smokeReport(output) {
  const line = output.split('\n').find((l) => l.startsWith('SMOKE '))
  return line ? JSON.parse(line.slice(6)) : null
}

/**
 * Problems with a report (empty when it passed).
 * @param {any} report @param {{ csv: string, out: string }} files the command-line file and the save path
 * @returns {string[]}
 */
export function smokeProblems(report, { csv, out }) {
  const problems = []
  const need = ['openFile', 'saveFile', 'saveFileAs', 'setDocumentState', 'onMenu', 'onOpenFile', 'onSaveRequest']
  if (!report.page?.bridge || need.some((k) => !report.page.bridge.includes(k))) problems.push('preload bridge missing')
  if (report.page?.node) problems.push('Node is reachable from the page')
  if (report.serviceWorkers !== 0) problems.push(`the web app's service worker registered in the desktop app (${report.serviceWorkers})`)
  if (report.page?.aiStatus !== 200) problems.push('the local server API did not answer')
  if (report.page?.remoteFetch !== 'blocked') problems.push('the page could reach a remote site')
  if (!report.page?.grid) problems.push('grid did not render')
  if (!String(report.page?.url ?? '').startsWith('http://127.0.0.1:')) problems.push('window is not on the local server')
  if (report.prefs?.contextIsolation !== true || report.prefs?.nodeIntegration !== false || report.prefs?.sandbox !== true) problems.push('unsafe web preferences')
  const flow = report.flow ?? {}
  if (flow.opened !== 'smoke-input' || flow.recent !== csv) problems.push('the command-line file was not opened and remembered')
  if (flow.dirtyAfterEdit !== true) problems.push('typing did not mark the window edited')
  if (flow.saved !== true || flow.afterSave?.dirty !== false || flow.afterSave?.path !== out || !(flow.afterSave?.size > 0) || flow.afterSave?.recent !== out) problems.push('save did not write the file')
  if (flow.dirtyBeforeRevert !== true || flow.afterRevert?.dirty !== false || flow.afterRevert?.path !== out) problems.push('revert to saved did not reload the file')
  let saved = ''
  try {
    saved = readFileSync(out, 'utf8')
  } catch {
    // reported below
  }
  if (!saved.includes('42')) problems.push('the saved file does not hold the edit')
  return problems
}
