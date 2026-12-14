/**
 * The problem report the user saves from Help → Report a Problem: a .zip with
 * report.json (what they chose to include), README.txt (what is in it and what to do
 * with it) and, only when they tick it, workbook.sheet (a copy of the open workbook).
 * Nothing is sent anywhere: the user decides what to do with the file.
 *
 * Pure apart from the lazily loaded zip writer (JSZip, the one the .xlsx and .ods writers
 * use); checked in tests/diagnostics/report.test.ts.
 */
import type { LogEntry } from './log'
import { scrub, scrubStack } from './scrub'

export const REPORT_FORMAT = 'spreadsheet-app-problem-report'
export const REPORT_FORMAT_VERSION = 1
export const WORKBOOK_FILE = 'workbook.sheet'

export interface ReportChoices {
  environment: boolean
  errors: boolean
  settings: boolean
  features: boolean
  workbook: boolean
}

export const DEFAULT_CHOICES: Readonly<ReportChoices> = Object.freeze({ environment: true, errors: true, settings: true, features: true, workbook: false })

export interface ReportInput {
  createdAt: number
  appVersion: string
  whatHappened: string
  steps: string
  choices: ReportChoices
  environment: Record<string, unknown>
  errors: readonly LogEntry[]
  /** Errors not stored because too many came at once. */
  droppedErrors?: number
  settings: Record<string, unknown>
  features: Record<string, unknown>
}

export interface ReportErrorJson {
  time: string
  lastTime?: string
  count: number
  kind: string
  message: string
  stack?: string
  version: string
  context?: string
}

export interface ReportJson {
  format: typeof REPORT_FORMAT
  formatVersion: number
  createdAt: string
  appVersion: string
  description: { whatHappened: string; stepsToReproduce: string }
  included: ReportChoices
  environment?: Record<string, unknown>
  errors?: ReportErrorJson[]
  droppedErrors?: number
  settings?: Record<string, unknown>
  features?: Record<string, unknown>
  /** Present (true) only when the user chose to include a copy of the workbook, as workbook.sheet. */
  workbookFile?: string
}

const MAX_TEXT = 5000
/** Newest errors kept in a report. */
export const MAX_REPORT_ERRORS = 200

const iso = (time: number) => new Date(time).toISOString()

/** One log entry as written into report.json, scrubbed again (entries written by older versions too). */
export function reportError(entry: LogEntry): ReportErrorJson {
  const out: ReportErrorJson = { time: iso(entry.time), count: entry.count, kind: entry.kind, message: scrub(entry.message, { max: 1000 }), version: entry.version }
  if (entry.lastTime) out.lastTime = iso(entry.lastTime)
  const stack = scrubStack(entry.stack)
  if (stack) out.stack = stack
  if (entry.context) out.context = scrub(entry.context, { max: 200 })
  return out
}

export function buildReport(input: ReportInput): ReportJson {
  const { choices } = input
  const report: ReportJson = {
    format: REPORT_FORMAT,
    formatVersion: REPORT_FORMAT_VERSION,
    createdAt: iso(input.createdAt),
    appVersion: input.appVersion,
    // The user's own words, as typed: they read them before saving.
    description: { whatHappened: input.whatHappened.trim().slice(0, MAX_TEXT), stepsToReproduce: input.steps.trim().slice(0, MAX_TEXT) },
    included: { ...choices },
  }
  if (choices.environment) report.environment = input.environment
  if (choices.errors) {
    report.errors = input.errors.slice(-MAX_REPORT_ERRORS).map(reportError)
    if (input.droppedErrors) report.droppedErrors = input.droppedErrors
  }
  if (choices.settings) report.settings = input.settings
  if (choices.features) report.features = input.features
  if (choices.workbook) report.workbookFile = WORKBOOK_FILE
  return report
}

export function buildReadme(report: ReportJson): string {
  const lines = [
    'Spreadsheet problem report',
    '==========================',
    '',
    `Created ${report.createdAt} by Spreadsheet ${report.appVersion} (Help > Report a Problem).`,
    '',
    'This file was saved on your computer and has not been sent anywhere.',
    'You decide what to do with it: read it, attach it to an e-mail or an issue, or delete it.',
    '',
    'What is inside',
    '--------------',
    '- README.txt: this file.',
    '- report.json: what you typed in the dialog, and the parts you chose to include:',
    `    app, browser and system information: ${report.included.environment ? 'included' : 'not included'}`,
    `    recent errors from the local error log: ${report.included.errors ? `included (${report.errors?.length ?? 0})` : 'not included'}`,
    `    your Customise preferences: ${report.included.settings ? 'included' : 'not included'}`,
    `    the list of features and flags: ${report.included.features ? 'included' : 'not included'}`,
    report.included.workbook
      ? `- ${WORKBOOK_FILE}: a copy of the workbook that was open. IT CONTAINS YOUR DATA (every cell, formula and sheet name). Remove it before sharing this file if that is not what you want.`
      : '- No copy of the workbook is included: no cell contents, formulas, sheet names or file names.',
    '',
    'Error messages in the log are cleaned before they are stored: file paths, e-mail addresses,',
    'web addresses (other than the app\'s own), tokens, long numbers, quoted text and formulas are',
    'replaced by placeholders such as <path>, <email>, <url>, <secret>, <number>, <text> and <formula>.',
    '',
  ]
  return lines.join('\n')
}

/** `spreadsheet-report-YYYY-MM-DD-HHMM.zip`, in local time. */
export function reportFileName(date: Date): string {
  const two = (n: number) => String(n).padStart(2, '0')
  return `spreadsheet-report-${date.getFullYear()}-${two(date.getMonth() + 1)}-${two(date.getDate())}-${two(date.getHours())}${two(date.getMinutes())}.zip`
}

/** The .zip: report.json, README.txt, and workbook.sheet only when the report says it is included. */
export async function buildReportZip(report: ReportJson, workbook?: Uint8Array | null): Promise<Uint8Array> {
  const { default: JSZip } = await import('jszip')
  const zip = new JSZip()
  zip.file('README.txt', buildReadme(report))
  zip.file('report.json', JSON.stringify(report, null, 2))
  if (report.workbookFile && workbook) zip.file(WORKBOOK_FILE, workbook)
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' })
}

/** "Chrome 131", "Firefox 133", "Safari 18", "Electron 39 (Chrome 142)"… from a user-agent string. */
export function browserName(userAgent: string): string {
  const version = (re: RegExp) => re.exec(userAgent)?.[1]
  const electron = version(/Electron\/(\d+)/)
  const chrome = version(/(?:Chrome|Chromium)\/(\d+)/)
  if (electron) return `Electron ${electron}${chrome ? ` (Chrome ${chrome})` : ''}`
  const edge = version(/Edg\/(\d+)/)
  if (edge) return `Edge ${edge}`
  const firefox = version(/Firefox\/(\d+)/)
  if (firefox) return `Firefox ${firefox}`
  if (chrome) return `Chrome ${chrome}`
  const safari = /Safari\//.test(userAgent) ? version(/Version\/(\d+(?:\.\d+)?)/) : undefined
  if (safari) return `Safari ${safari}`
  return 'Unknown browser'
}

/** "macOS", "Windows", "Linux"… (no versions: they add little and narrow down the machine). */
export function osName(userAgent: string, platform = ''): string {
  const text = `${platform} ${userAgent}`
  if (/Mac|iPhone|iPad/.test(text)) return /iPhone|iPad/.test(text) ? 'iOS' : 'macOS'
  if (/Win/.test(text)) return 'Windows'
  if (/Android/.test(text)) return 'Android'
  if (/CrOS/.test(text)) return 'ChromeOS'
  if (/Linux/.test(text)) return 'Linux'
  return 'Unknown'
}

/** The short text "Copy summary" puts on the clipboard: version, browser, the last five error messages. */
export function buildSummary(input: { appVersion: string; userAgent: string; platform?: string; errors: readonly LogEntry[]; createdAt?: number }): string {
  const last = input.errors.slice(-5).reverse()
  const lines = [
    `Spreadsheet ${input.appVersion} — ${browserName(input.userAgent)} on ${osName(input.userAgent, input.platform)}`,
    `Summary made ${iso(input.createdAt ?? Date.now())}`,
    last.length ? `Last ${last.length} error${last.length === 1 ? '' : 's'} (newest first):` : 'No errors in the local log.',
    ...last.map((e) => `- ${iso(e.time)} [${e.kind}]${e.count > 1 ? ` ×${e.count}` : ''} ${scrub(e.message, { max: 300 })}`),
  ]
  return lines.join('\n')
}
