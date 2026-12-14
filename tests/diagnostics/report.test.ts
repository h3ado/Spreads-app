import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { makeEntry } from '../../src/diagnostics/log'
import { browserName, buildReadme, buildReport, buildReportZip, buildSummary, DEFAULT_CHOICES, osName, type ReportInput, reportFileName, WORKBOOK_FILE } from '../../src/diagnostics/report'

const CHROME = 'Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/142.0.0.0 Safari/537.36'

function input(overrides: Partial<ReportInput> = {}): ReportInput {
  return {
    createdAt: Date.UTC(2026, 11, 13, 9, 30),
    appVersion: '0.1.0',
    whatHappened: '  The chart vanished  ',
    steps: '1. Insert chart\n2. Undo',
    choices: { ...DEFAULT_CHOICES },
    environment: { browser: 'Chrome 142', os: 'macOS' },
    errors: [makeEntry('error', new Error('boom'), {}, Date.UTC(2026, 11, 13, 9, 0)), makeEntry('console', 'second', {}, Date.UTC(2026, 11, 13, 9, 1))],
    droppedErrors: 3,
    settings: { theme: 'dark' },
    features: { flags: { VITE_FAST_MOUNT: 'default' } },
    ...overrides,
  }
}

describe('report.json', () => {
  it('holds what the user chose, and the description as typed', () => {
    const report = buildReport(input())
    expect(report).toMatchObject({
      format: 'spreadsheet-app-problem-report',
      formatVersion: 1,
      createdAt: '2026-12-13T09:30:00.000Z',
      appVersion: '0.1.0',
      description: { whatHappened: 'The chart vanished', stepsToReproduce: '1. Insert chart\n2. Undo' },
      included: { environment: true, errors: true, settings: true, features: true, workbook: false },
      environment: { browser: 'Chrome 142' },
      settings: { theme: 'dark' },
      droppedErrors: 3,
    })
    expect(report.errors).toEqual([
      expect.objectContaining({ kind: 'error', message: 'boom', count: 1, time: '2026-12-13T09:00:00.000Z' }),
      expect.objectContaining({ kind: 'console', message: 'second' }),
    ])
    expect(report.workbookFile).toBeUndefined()
  })
  it('leaves out every unticked part', () => {
    const report = buildReport(input({ choices: { environment: false, errors: false, settings: false, features: false, workbook: false } }))
    expect(Object.keys(report).sort()).toEqual(['appVersion', 'createdAt', 'description', 'format', 'formatVersion', 'included'])
  })
  it('scrubs error messages again (entries stored by older versions)', () => {
    const old = { ...makeEntry('error', 'x'), message: 'failed for /Users/alice/pay.xlsx', stack: 'at http://example.com/x?token=1' }
    const [error] = buildReport(input({ errors: [old] })).errors!
    expect(error.message).toBe('failed for <path>')
    expect(error.stack).toBe('at <url>')
  })
  it('names the workbook file only when chosen', () => {
    expect(buildReport(input({ choices: { ...DEFAULT_CHOICES, workbook: true } })).workbookFile).toBe(WORKBOOK_FILE)
    expect(DEFAULT_CHOICES.workbook).toBe(false)
  })
})

describe('report zip', () => {
  const workbook = new TextEncoder().encode(JSON.stringify({ sheets: { s1: { cellData: { 0: { 0: { v: 'Top secret salary' } } } } } }))

  it('has report.json and README.txt, and no workbook unless chosen', async () => {
    const zip = await JSZip.loadAsync(await buildReportZip(buildReport(input()), workbook))
    expect(Object.keys(zip.files).sort()).toEqual(['README.txt', 'report.json'])
    const json = await zip.file('report.json')!.async('string')
    expect(JSON.parse(json).errors).toHaveLength(2)
    expect(json).not.toContain('Top secret salary')
    const readme = await zip.file('README.txt')!.async('string')
    expect(readme).toContain('has not been sent anywhere')
    expect(readme).toContain('No copy of the workbook is included')
  })
  it('adds workbook.sheet when chosen, and says so in the README', async () => {
    const report = buildReport(input({ choices: { ...DEFAULT_CHOICES, workbook: true } }))
    const zip = await JSZip.loadAsync(await buildReportZip(report, workbook))
    expect(Object.keys(zip.files).sort()).toEqual(['README.txt', 'report.json', 'workbook.sheet'])
    expect(await zip.file('workbook.sheet')!.async('string')).toContain('Top secret salary')
    expect(buildReadme(report)).toContain('IT CONTAINS YOUR DATA')
  })
})

describe('names and summary', () => {
  it('file name: spreadsheet-report-YYYY-MM-DD-HHMM.zip in local time', () => {
    expect(reportFileName(new Date(2026, 0, 5, 7, 3))).toBe('spreadsheet-report-2026-01-05-0703.zip')
  })
  it('browser and OS from the user agent', () => {
    expect(browserName(CHROME)).toBe('Chrome 142')
    expect(browserName('Mozilla/5.0 (Windows NT 10.0; Win64; x64; rv:133.0) Gecko/20100101 Firefox/133.0')).toBe('Firefox 133')
    expect(browserName('Mozilla/5.0 (Macintosh) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/18.2 Safari/605.1.15')).toBe('Safari 18.2')
    expect(browserName(`${CHROME} Electron/39.2.0`)).toBe('Electron 39 (Chrome 142)')
    expect(browserName('Mozilla/5.0 (Windows NT 10.0) AppleWebKit/537.36 Chrome/131.0 Safari/537.36 Edg/131.0')).toBe('Edge 131')
    expect(osName(CHROME)).toBe('macOS')
    expect(osName('X11; Linux x86_64')).toBe('Linux')
    expect(osName('', 'Win32')).toBe('Windows')
  })
  it('summary: version, browser and the last five messages, newest first, scrubbed', () => {
    const errors = Array.from({ length: 7 }, (_, i) => ({ ...makeEntry('error', `e${i}`, {}, Date.UTC(2026, 0, 1, 0, i)), count: i === 6 ? 3 : 1 }))
    errors[5] = { ...errors[5], message: 'mail bob@example.com' }
    const text = buildSummary({ appVersion: '0.1.0', userAgent: CHROME, errors, createdAt: 0 })
    const lines = text.split('\n')
    expect(lines[0]).toBe('Spreadsheet 0.1.0 — Chrome 142 on macOS')
    expect(lines[2]).toBe('Last 5 errors (newest first):')
    expect(lines.slice(3)).toEqual([
      '- 2026-01-01T00:06:00.000Z [error] ×3 e6',
      '- 2026-01-01T00:05:00.000Z [error] mail <email>',
      '- 2026-01-01T00:04:00.000Z [error] e4',
      '- 2026-01-01T00:03:00.000Z [error] e3',
      '- 2026-01-01T00:02:00.000Z [error] e2',
    ])
    expect(buildSummary({ appVersion: '1', userAgent: '', errors: [] })).toContain('No errors in the local log.')
  })
})
