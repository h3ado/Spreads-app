/**
 * Small workbooks, each with one waterfall chart (an Office 2016 "chartEx" chart),
 * that differ in one packaging detail, to find out which detail Excel needs to open
 * a chartEx export without offering to repair it.
 *
 * Usage: node scripts/xlsx-chartex-variants.mjs <output-folder>
 *        node scripts/xlsx-chartex-variants.mjs --funnel <output-folder>
 * VARIANTS.txt in the folder lists what each file changes.
 *
 * --funnel: single-funnel files in the current (verified) packaging, one per candidate
 * namespace for the mc:Choice Requires prefix, to find the one Excel 16 draws.
 *
 * The base file is this app's own export (one waterfall over Data!A1:B7); every
 * variant patches that export. This is a diagnostic script: the narrow string
 * patches here never run in the app.
 */
import { mkdirSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { dirname, join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import JSZip from 'jszip'
import { createServer } from 'vite'

const root = resolve(dirname(fileURLToPath(import.meta.url)), '..')
const funnelMode = process.argv[2] === '--funnel'
const out = funnelMode ? process.argv[3] : process.argv[2]
if (!out) {
  console.error('Usage: node scripts/xlsx-chartex-variants.mjs [--funnel] <output-folder>')
  process.exit(1)
}
mkdirSync(out, { recursive: true })

const server = await createServer({ root, cacheDir: join(tmpdir(), 'spreadsheet-xlsx-chartex-variants-vite'), logLevel: 'error', server: { middlewareMode: true, hmr: false }, appType: 'custom', optimizeDeps: { noDiscovery: true } })
const io = await server.ssrLoadModule('/src/io/index.ts')
const { createSpec } = await server.ssrLoadModule('/src/charts/model.ts')
// The style and colour parts Excel writes next to chart parts (exported for the variants).
const parts = await server.ssrLoadModule('/src/io/xlsx/chart-style.ts')

if (funnelMode) {
  const stages = [['Stage', 'Deals'], ['Leads', 500], ['Qualified', 320], ['Proposal', 180], ['Negotiation', 90], ['Won', 45]]
  const cells = {}
  stages.forEach((row, r) => { cells[r] = Object.fromEntries(row.map((v, c) => [c, { v, t: typeof v === 'number' ? 2 : 1 }])) })
  const funnel = createSpec({ id: 'f', type: 'funnel', subtype: 'default', source: { sheetId: 's1', range: { startRow: 0, endRow: 5, startColumn: 0, endColumn: 1 } } })
  funnel.title = 'Pipeline'
  const book = {
    id: 'wb', appVersion: '1', locale: 'enUS', styles: {}, sheetOrder: ['s1'],
    sheets: { s1: { id: 's1', name: 'Data', cellData: cells } },
    resources: [{ name: 'SHEET_DRAWING_PLUGIN', data: JSON.stringify({ s1: { data: { f: { subUnitId: 's1', drawingId: 'f', drawingType: 8, componentKey: 'sheet-chart', data: { spec: funnel }, transform: { left: 300, top: 40, width: 480, height: 300 } } }, order: ['f'] } }) }],
  }
  const bytes = await io.encodeFile('xlsx', book)
  await server.close()
  const candidates = [
    ['cx', 'http://schemas.microsoft.com/office/drawing/2014/chartex'],
    ['cx1', 'http://schemas.microsoft.com/office/drawing/2015/9/8/chartex'],
    ['cx2', 'http://schemas.microsoft.com/office/drawing/2015/10/21/chartex'],
    ['cx3', 'http://schemas.microsoft.com/office/drawing/2016/5/9/chartex'],
    ['cx4', 'http://schemas.microsoft.com/office/drawing/2016/5/10/chartex'],
    ['cx5', 'http://schemas.microsoft.com/office/drawing/2016/5/11/chartex'],
    ['cx6', 'http://schemas.microsoft.com/office/drawing/2016/5/12/chartex'],
  ]
  const lines = []
  for (const [prefix, ns] of candidates) {
    const zip = await JSZip.loadAsync(bytes)
    const path = 'xl/drawings/drawing1.xml'
    const drawing = await zip.file(path).async('string')
    const patched = drawing.replace(/<mc:Choice xmlns:(\w+)="[^"]*" Requires="\1">/, `<mc:Choice xmlns:${prefix}="${ns}" Requires="${prefix}">`)
    if (patched === drawing && prefix !== 'cx1') throw new Error('The Choice element was not found.')
    zip.file(path, patched)
    const file = `funnel-${prefix}.xlsx`
    writeFileSync(join(out, file), await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }))
    lines.push(`${file}\n  mc:Choice Requires="${prefix}" with xmlns:${prefix}="${ns}"\n`)
    console.log(file)
  }
  writeFileSync(join(out, 'VARIANTS.txt'), `Each file holds one funnel chart "Pipeline" over Data!A1:B6 (Leads 500 down to Won 45), in the packaging that opened cleanly (v11).\nOnly the namespace of the mc:Choice Requires prefix differs. Note which one Excel draws as a funnel instead of the fallback text.\n\n${lines.join('\n')}`)
  console.log(`Wrote ${lines.length} funnel variants and VARIANTS.txt to ${out}`)
  process.exit(0)
}

const rows = [['Step', 'Amount'], ['Start', 100], ['Sales', 40], ['Costs', -25], ['Tax', -10], ['Other', 5], ['End', 110]]
const cellData = {}
rows.forEach((row, r) => { cellData[r] = Object.fromEntries(row.map((v, c) => [c, { v, t: typeof v === 'number' ? 2 : 1 }])) })
const spec = createSpec({ id: 'w', type: 'waterfall', subtype: 'default', source: { sheetId: 's1', range: { startRow: 0, endRow: 6, startColumn: 0, endColumn: 1 } } })
spec.title = 'Bridge'
spec.options.totals = [5]
const workbook = {
  id: 'wb', appVersion: '1', locale: 'enUS', styles: {}, sheetOrder: ['s1'],
  sheets: { s1: { id: 's1', name: 'Data', cellData } },
  resources: [{ name: 'SHEET_DRAWING_PLUGIN', data: JSON.stringify({ s1: { data: { w: { subUnitId: 's1', drawingId: 'w', drawingType: 8, componentKey: 'sheet-chart', data: { spec }, transform: { left: 300, top: 40, width: 480, height: 300 } } }, order: ['w'] } }) }],
}
// The packaging before the fix (the exporter now writes v11's packaging by default).
const base = await io.encodeFile('xlsx', workbook, { chartEx: 'minimal' })

// Also: "show icon only" icon sets, alone and with other rules on the same cells (MINOR 3).
const iconRule = (cfId, column) => ({
  cfId, stopIfTrue: false, ranges: [{ startRow: 0, endRow: 9, startColumn: column, endColumn: column }],
  rule: { type: 'iconSet', isShowValue: false, config: [4, 3, 2, 1, 0].map((k, i) => ({ operator: i < 4 ? 'greaterThanOrEqual' : 'lessThan', value: { type: 'num', value: i < 4 ? 8 - 2 * i : 2 }, iconType: '5Rating', iconId: String(k) })) },
})
const averageRule = (cfId, column) => ({ cfId, stopIfTrue: false, ranges: [{ startRow: 0, endRow: 9, startColumn: column, endColumn: column }], rule: { type: 'highlightCell', subType: 'average', operator: 'greaterThan', style: { bg: { rgb: '#C6EFCE' } } } })
const numbers = {}
for (let r = 0; r < 10; r++) numbers[r] = { 0: { v: r, t: 2 }, 1: { v: r, t: 2 } }
const iconBook = (rules) => ({
  id: 'wb', appVersion: '1', locale: 'enUS', styles: {}, sheetOrder: ['s1'],
  sheets: { s1: { id: 's1', name: 'Icons', cellData: numbers } },
  resources: [{ name: 'SHEET_CONDITIONAL_FORMATTING_PLUGIN', data: JSON.stringify({ s1: rules }) }],
})
const iconAlone = await io.encodeFile('xlsx', iconBook([iconRule('a', 0)]))
const iconWithAverage = await io.encodeFile('xlsx', iconBook([iconRule('a', 0), averageRule('b', 1), iconRule('c', 1)]))
const iconAfterAverage = await io.encodeFile('xlsx', iconBook([averageRule('b', 0), iconRule('c', 0)]))
await server.close()

const CHART = 'xl/charts/chartEx1.xml'
const DRAWING = 'xl/drawings/drawing1.xml'
const CX = 'http://schemas.microsoft.com/office/drawing/2014/chartex'

async function variant(file, description, ...changes) {
  const zip = await JSZip.loadAsync(base)
  for (const change of changes) await change(zip)
  writeFileSync(join(out, file), await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }))
  list.push(`${file}\n  ${description}\n`)
  console.log(file)
}

const edit = (path, fn) => async (zip) => zip.file(path, fn(await zip.file(path).async('string')))

/** Adds Excel's chart style and colour parts, linked from the chartEx part. */
const styleParts = async (zip) => {
  zip.file('xl/charts/style1.xml', parts.chartStyleXml(410))
  zip.file('xl/charts/colors1.xml', parts.chartColorsXml())
  zip.file('xl/charts/_rels/chartEx1.xml.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.microsoft.com/office/2011/relationships/chartStyle" Target="style1.xml"/><Relationship Id="rId2" Type="http://schemas.microsoft.com/office/2011/relationships/chartColorStyle" Target="colors1.xml"/></Relationships>')
  await edit('[Content_Types].xml', (xml) => xml.replace('</Types>', '<Override PartName="/xl/charts/style1.xml" ContentType="application/vnd.ms-office.chartstyle+xml"/><Override PartName="/xl/charts/colors1.xml" ContentType="application/vnd.ms-office.chartcolorstyle+xml"/></Types>'))(zip)
}
const fallbackId0 = edit(DRAWING, (xml) => xml.replace(/(<mc:Fallback><xdr:sp[^>]*><xdr:nvSpPr>)<xdr:cNvPr id="\d+" name="[^"]*"\/>/, '$1<xdr:cNvPr id="0" name=""/>'))
const noAlternateContent = edit(DRAWING, (xml) => xml.replace(/<mc:AlternateContent[^>]*><mc:Choice[^>]*>([\s\S]*?)<\/mc:Choice><mc:Fallback>[\s\S]*?<\/mc:Fallback><\/mc:AlternateContent>/, '$1'))
const requiresCx = edit(DRAWING, (xml) => xml.replace(/<mc:Choice xmlns:cx1="[^"]*" Requires="cx1">/, `<mc:Choice xmlns:cx="${CX}" Requires="cx">`))
const printSettings = edit(CHART, (xml) => xml.replace('</cx:chartSpace>', '<cx:printSettings><cx:headerFooter/><cx:pageMargins l="0.7" r="0.7" t="0.75" b="0.75" header="0.3" footer="0.3"/><cx:pageSetup/></cx:printSettings></cx:chartSpace>'))
const noFormulas = edit(CHART, (xml) => xml.replace(/<cx:f>[^<]*<\/cx:f>/g, ''))
const mcOnRoot = edit(DRAWING, (xml) => xml.replace('<xdr:wsDr ', '<xdr:wsDr xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '))
const spPr = edit(CHART, (xml) => xml.replace('</cx:plotArea>', '</cx:plotArea>').replace('</cx:chart>', '</cx:chart><cx:spPr><a:solidFill><a:schemeClr val="bg1"/></a:solidFill><a:ln><a:noFill/></a:ln></cx:spPr>'))
const creationId = edit(DRAWING, (xml) => xml.replace(/<mc:Choice([^>]*)><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="(\d+)" name="([^"]*)"\/>/, '<mc:Choice$1><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="$2" name="$3"><a:extLst><a:ext uri="{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}"><a16:creationId xmlns:a16="http://schemas.microsoft.com/office/drawing/2014/main" id="{2E7A1BA0-0000-4000-8000-000000000001}"/></a:ext></a:extLst></xdr:cNvPr>'))

const list = []
await variant('v00-baseline.xlsx', 'The current export unchanged (expected: repair prompt, as reported).')
await variant('v01-style-colors.xlsx', 'Adds xl/charts/style1.xml (chartStyle) and colors1.xml (chartColorStyle) with relationships from chartEx1.xml and content types — Excel writes both next to every chart.', styleParts)
await variant('v02-fallback-id0.xlsx', 'Fallback shape gets cNvPr id="0" name="" (as Excel writes it) instead of repeating the chart frame\'s id.', fallbackId0)
await variant('v03-no-alternate-content.xlsx', 'The graphicFrame directly in the anchor, without mc:AlternateContent/Fallback.', noAlternateContent)
await variant('v04-requires-cx-2014.xlsx', 'mc:Choice Requires="cx" with the 2014 chartex namespace instead of cx1 (2015/9/8).', requiresCx)
await variant('v05-print-settings.xlsx', 'Adds cx:printSettings at the end of the chartEx part.', printSettings)
await variant('v06-no-formulas.xlsx', 'All cx:f references removed: cached values only.', noFormulas)
await variant('v07-mc-on-root.xlsx', 'xmlns:mc declared on the drawing root as well.', mcOnRoot)
await variant('v08-chart-spPr.xlsx', 'Adds cx:spPr after cx:chart in the chartEx part.', spPr)
await variant('v09-creation-id.xlsx', 'Adds the a16:creationId extension to the chart frame cNvPr, as Excel 2016+ writes.', creationId)
await variant('v10-style-fallback-print.xlsx', 'v01 + v02 + v05 together.', styleParts, fallbackId0, printSettings)
await variant('v11-everything.xlsx', 'v01 + v02 + v05 + v07 + v08 + v09 together (closest to an Excel-written file).', styleParts, fallbackId0, printSettings, mcOnRoot, spPr, creationId)
await variant('v12-everything-no-ac.xlsx', 'v11 without mc:AlternateContent.', styleParts, fallbackId0, printSettings, mcOnRoot, spPr, creationId, noAlternateContent)
await variant('v13-everything-requires-cx.xlsx', 'v11 with Requires="cx" (2014 namespace).', styleParts, fallbackId0, printSettings, mcOnRoot, spPr, creationId, requiresCx)

writeFileSync(join(out, 'icons-a-alone.xlsx'), iconAlone)
writeFileSync(join(out, 'icons-b-icon-rule-first.xlsx'), iconWithAverage)
writeFileSync(join(out, 'icons-c-average-rule-first.xlsx'), iconAfterAverage)
list.push('icons-a-alone.xlsx\n  Icons!A1:A10 (0-9): one 5-rating icon set with "show icon only" (showValue="0"). Expected: bars only, no numbers.\n')
list.push('icons-b-icon-rule-first.xlsx\n  Column A as in icons-a; column B: the icon set at higher priority than an "above average" fill on the same cells.\n')
list.push('icons-c-average-rule-first.xlsx\n  Column A: an "above average" fill first, then the icon-only icon set (the order of 02-conditional-formatting.xlsx column D). If only this one shows numbers, Excel drops "icon only" behind an earlier rule.\n')

writeFileSync(join(out, 'VARIANTS.txt'), `Files v00-v13 hold one waterfall chart "Bridge" over Data!A1:B7 (End is a total).\nOpen each in Excel and note which open without the repair prompt and draw the chart.\nThe icons-* files check "show icon only" (MINOR 3).\n\n${list.join('\n')}`)
console.log(`Wrote ${list.length} variants and VARIANTS.txt to ${out}`)
