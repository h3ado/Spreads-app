import type { IWorkbookData } from '@univerjs/presets'
import { readFileSync } from 'node:fs'
import { describe, expect, it } from 'vitest'
import { appPartItemId } from '../../src/io/xlsx/app-parts'
import { encodeFile, FileReport } from '../../src/io/index'
import { exportWorkbook, importBytes, readParts } from './helpers'

const manifest = JSON.parse(readFileSync(new URL('../../examples/plugins/text-tools.saplugin.json', import.meta.url), 'utf8'))

const dataRows = [['Region', 'Revenue'], ['North', 100], ['South', 120]]
const dataCells: Record<number, Record<number, { v: string | number; t: number }>> = {}
dataRows.forEach((line, r) => { dataCells[r] = Object.fromEntries(line.map((v, c) => [c, { v, t: typeof v === 'number' ? 2 : 1 }])) })

const pivot = {
  id: 'pivot-sales', name: 'Sales',
  source: { kind: 'range', sheetId: 'data', range: { startRow: 0, endRow: 2, startColumn: 0, endColumn: 1 } },
  rows: [{ column: 'Region', subtotal: true }], columns: [], filters: [],
  values: [{ column: 'Revenue', aggregate: 'sum', showAs: 'none' }],
  options: { layout: 'compact', repeatLabels: false, totalRow: true, totalColumn: true, emptyText: '' },
  anchor: { sheetId: 'report', row: 2, column: 1 }, footprint: { rows: 4, columns: 2 }, chartArea: null, chartIds: [],
}

const resources = {
  SHEET_PLUGINS_PLUGIN: { version: 1, plugins: [{ manifest, enabled: false }, { manifest: { ...manifest, id: 'com.example.bad', source: 'import("x")' }, enabled: true }] },
  SHEET_SCHEDULES_PLUGIN: { version: 1, items: {
    'connection:conn-1': { mode: 'interval', minutes: 15, lastRun: '2026-12-14T10:00:00.000Z', lastResult: 'ok' },
    'query:q-1': { mode: 'daily', time: '07:30', paused: true },
    'pivot:pivot-sales': { mode: 'weekdays', time: '09:00', catchUp: false },
    'pivot:pivot-gone': { mode: 'open' },
  } },
  SHEET_ALERTS_PLUGIN: { version: 1, items: {
    'alert-cash': { id: 'alert-cash', name: 'Cash low', target: { kind: 'cell', sheetId: 'report', row: 0, column: 3 }, condition: { kind: 'below', threshold: 0 }, message: 'Cash went negative', cooldownMinutes: 30 },
    'alert-name': { id: 'alert-name', name: 'Total up', target: { kind: 'name', name: 'Total' }, condition: { kind: 'changes' }, enabled: false },
  } },
  SHEET_BRANCHES_PLUGIN: { version: 1, current: 'b-plan', mainHeadVersionId: 'v-main-9', branches: [{ id: 'b-plan', name: 'Plan B', baseVersionId: 'v-base-1', baseSha256: 'ab'.repeat(32), parent: 'main', createdAt: 1765700000000, headVersionId: undefined }] },
  SHEET_DATA_PLUGIN: { version: 3, tables: [], model: { relationships: [], measures: [], calculatedColumns: [], diagram: [] }, dataSheets: [], pivots: [pivot] },
}

const book = {
  id: 'wb', name: 'Ops', appVersion: '1', locale: 'enUS', styles: {},
  sheetOrder: ['data', 'report'],
  sheets: {
    data: { id: 'data', name: 'Data', cellData: dataCells },
    report: { id: 'report', name: 'Report & cash', cellData: { 0: { 3: { v: 5, t: 2 } } } },
  },
  resources: Object.entries(resources).map(([name, value]) => ({ name, data: JSON.stringify(value) })),
} as unknown as IWorkbookData

describe('app-only data in .xlsx custom XML parts', () => {
  it('writes one part per feature in the urn:spreadsheet-app namespace', async () => {
    const report = new FileReport()
    const parts = await readParts(await exportWorkbook(book, report))
    const items = parts.paths.filter((p) => /^customXml\/item\d+\.xml$/.test(p))
    const roots = await Promise.all(items.map(async (p) => (await parts.xml(p)).documentElement.namespaceURI))
    expect(roots).toEqual(expect.arrayContaining(['urn:spreadsheet-app:plugins', 'urn:spreadsheet-app:schedules', 'urn:spreadsheet-app:alerts', 'urn:spreadsheet-app:branches']))
    const props = await Promise.all(parts.paths.filter((p) => /itemProps\d+\.xml$/.test(p)).map((p) => parts.text(p)))
    expect(props.some((text) => text.includes(appPartItemId('alerts')) && text.includes('ds:uri="urn:spreadsheet-app:alerts"'))).toBe(true)
    expect(appPartItemId('alerts')).toMatch(/^\{[0-9A-F]{8}-[0-9A-F]{4}-4[0-9A-F]{3}-A[0-9A-F]{3}-[0-9A-F]{12}\}$/)
    expect(await parts.text('[Content_Types].xml')).toContain('application/vnd.openxmlformats-officedocument.customXmlProperties+xml')
    // Cell targets name their sheet; the pivot schedule names its pivot's cell.
    const alertsPart = await parts.text(items[roots.indexOf('urn:spreadsheet-app:alerts')])
    expect(alertsPart).toContain('&quot;sheet&quot;:&quot;Report &amp; cash&quot;')
    const schedulesPart = await parts.text(items[roots.indexOf('urn:spreadsheet-app:schedules')])
    expect(schedulesPart).toContain('&quot;pivot&quot;:{&quot;sheet&quot;:&quot;Report &amp; cash&quot;,&quot;row&quot;:2,&quot;column&quot;:1}')

    const lines = report.items.map((item) => `${item.severity} ${item.part}: ${item.message}`)
    expect(lines).toContain('info Plugins: 1 workbook plugin saved in the file for this app; Excel keeps them but does not run them. When the file is opened here they wait for "Enable plugins".')
    expect(lines).toContain('info Scheduled refresh: 3 refresh schedules saved in the file for this app; Excel does not run them')
    expect(lines).toContain('dropped Scheduled refresh: 1 schedule for pivot tables that no longer exist were left out')
    expect(lines).toContain('info Alerts: 2 alert rules saved in the file for this app; Excel has no alerts')
    expect(lines).toContain('info Branches: The branch list (1 branch) was saved for this app; the branches\' saved states are kept only in .sheet files and in Version History on this computer')
    // The snapshots line stays: branch snapshots are .sheet-only.
    expect(lines).toContain('info Branches: Branch snapshots are saved only in .sheet files: the .xlsx holds the current branch ("Plan B") and the branch list')
    expect(lines.join('\n')).not.toMatch(/Branches are not saved/)
  })

  it('reads them back: plugins re-validated, sheets and pivots matched by name and cell', async () => {
    const back = await importBytes('ops.xlsx', await exportWorkbook(book))
    const report = back.sheet('Report & cash').id as string

    const plugins = back.resource<{ plugins: Array<{ manifest: { id: string; source: string }; enabled: boolean }> }>('SHEET_PLUGINS_PLUGIN')!
    expect(plugins.plugins.map((p) => [p.manifest.id, p.enabled])).toEqual([['com.example.texttools', false]])
    expect(plugins.plugins[0].manifest.source).toBe(manifest.source)

    const pivots = back.resource<{ pivots: Array<{ id: string; anchor: { sheetId: string; row: number; column: number } }> }>('SHEET_DATA_PLUGIN')!.pivots
    expect(pivots).toHaveLength(1)
    const schedules = back.resource<{ items: Record<string, unknown> }>('SHEET_SCHEDULES_PLUGIN')!.items
    expect(schedules).toEqual({
      'connection:conn-1': { mode: 'interval', minutes: 15, lastRun: '2026-12-14T10:00:00.000Z', lastResult: 'ok' },
      'query:q-1': { mode: 'daily', time: '07:30', paused: true },
      [`pivot:${pivots[0].id}`]: { mode: 'weekdays', time: '09:00', catchUp: false },
    })

    const alerts = back.resource<{ items: Record<string, { target: unknown; message?: string; enabled?: boolean }> }>('SHEET_ALERTS_PLUGIN')!.items
    expect(alerts['alert-cash'].target).toEqual({ kind: 'cell', sheetId: report, row: 0, column: 3 })
    expect(alerts['alert-cash'].message).toBe('Cash went negative')
    expect(alerts['alert-name']).toMatchObject({ target: { kind: 'name', name: 'Total' }, enabled: false })

    expect(back.resource('SHEET_BRANCHES_PLUGIN')).toEqual({ version: 1, current: 'b-plan', mainHeadVersionId: 'v-main-9', branches: [{ id: 'b-plan', name: 'Plan B', baseVersionId: 'v-base-1', baseSha256: 'ab'.repeat(32), parent: 'main', createdAt: 1765700000000 }] })

    const lines = back.report.items.map((item) => `${item.part}: ${item.message}`)
    expect(lines).toContain('Plugins: 1 workbook plugin read; they run only after you choose "Enable plugins"')
    expect(lines).toContain('Scheduled refresh: 3 refresh schedules read; nothing refreshes until you allow automatic refresh for this workbook')
    expect(lines).toContain('Alerts: 2 alert rules read')
    expect(lines.some((line) => line.startsWith('Branches: The branch list (1 branch) was read'))).toBe(true)
  })

  it('drops what no longer fits and reports a damaged part', async () => {
    const bytes = await exportWorkbook(book)
    const JSZip = (await import('jszip')).default
    const zip = await JSZip.loadAsync(bytes)
    for (const name of Object.keys(zip.files).filter((p) => /^customXml\/item\d+\.xml$/.test(p))) {
      const text = await zip.file(name)!.async('string')
      if (text.includes('urn:spreadsheet-app:alerts')) zip.file(name, text.replace('Report &amp; cash', 'Gone'))
      if (text.includes('urn:spreadsheet-app:branches')) zip.file(name, text.replace(/>\{.*\}</, '>{not json<'))
    }
    const back = await importBytes('ops.xlsx', await zip.generateAsync({ type: 'uint8array' }))
    expect(Object.keys(back.resource<{ items: object }>('SHEET_ALERTS_PLUGIN')!.items)).toEqual(['alert-name'])
    expect(back.resource('SHEET_BRANCHES_PLUGIN')).toBeUndefined()
    const lines = back.report.items.map((item) => `${item.severity} ${item.part}: ${item.message}`)
    expect(lines).toContain('dropped Alerts: 1 alert rule watching a sheet that is not in the file was left out')
    expect(lines).toContain('dropped Branches: The workbook\'s branches could not be read (the part is damaged)')
  })

  it('writes nothing for workbooks without them, and .xlsm keeps them too', async () => {
    const plain = { ...book, resources: [] } as IWorkbookData
    const parts = await readParts(await exportWorkbook(plain))
    expect(parts.paths.some((p) => p.startsWith('customXml/'))).toBe(false)
    const back = await importBytes('ops.xlsm', await encodeFile('xlsm', book, { report: new FileReport() }))
    expect(back.resource('SHEET_ALERTS_PLUGIN')).toBeDefined()
  })
})
