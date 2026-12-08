/**
 * Hand-made .xlsx fixtures for parts openpyxl cannot write (threaded comments,
 * chartEx charts, dynamic arrays, encrypted packages). Each starts from a small
 * openpyxl fixture (run scripts/xlsx-make-fixtures.py first) and patches in parts
 * written from the documented XML (ECMA-376 and Microsoft's [MS-XLSX] extensions).
 *
 * Run: node scripts/xlsx-make-fixtures.mjs
 */
import { readFileSync, writeFileSync } from 'node:fs'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import JSZip from 'jszip'

const OUT = join(dirname(fileURLToPath(import.meta.url)), '..', 'tests', 'fixtures', 'xlsx')
const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'

async function load(name) {
  return JSZip.loadAsync(readFileSync(join(OUT, name)))
}

async function save(zip, name) {
  const bytes = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' })
  writeFileSync(join(OUT, name), bytes)
  console.log(`${name}: ${bytes.length} bytes`)
}

async function edit(zip, path, change) {
  zip.file(path, change(await zip.file(path).async('string')))
}

/** Adds a relationship to a .rels part (creating it) and returns its id. */
async function addRel(zip, relsPath, type, target) {
  const existing = zip.file(relsPath) ? await zip.file(relsPath).async('string') : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'
  const ids = [...existing.matchAll(/Id="rId(\d+)"/g)].map((m) => Number(m[1]))
  const id = `rId${Math.max(0, ...ids) + 1}`
  zip.file(relsPath, existing.replace('</Relationships>', `<Relationship Id="${id}" Type="${type}" Target="${target}"/></Relationships>`))
  return id
}

async function addOverride(zip, part, type) {
  await edit(zip, '[Content_Types].xml', (xml) => xml.replace('</Types>', `<Override PartName="${part}" ContentType="${type}"/></Types>`))
}

/** Threaded comments with a reply and a resolved thread, plus the legacy fallbacks Excel writes. */
async function threadedComments() {
  const zip = await load('what-if.xlsx')
  const persons = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<personList xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments" xmlns:x="${MAIN}"><person displayName="Ana Analyst" id="{11111111-1111-4111-8111-111111111111}" userId="ana@example.com" providerId="AD"/><person displayName="Bob Builder" id="{22222222-2222-4222-8222-222222222222}" userId="bob@example.com" providerId="AD"/></personList>`
  const threads = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments" xmlns:x="${MAIN}"><threadedComment ref="B1" dT="2026-11-02T09:15:00.00" personId="{11111111-1111-4111-8111-111111111111}" id="{AAAAAAAA-0000-4000-8000-000000000001}"><text>Is this price final?</text></threadedComment><threadedComment ref="B1" dT="2026-11-02T10:30:00.00" personId="{22222222-2222-4222-8222-222222222222}" id="{AAAAAAAA-0000-4000-8000-000000000002}" parentId="{AAAAAAAA-0000-4000-8000-000000000001}"><text>Yes, signed off by sales.</text></threadedComment><threadedComment ref="B3" dT="2026-11-03T08:00:00.00" personId="{22222222-2222-4222-8222-222222222222}" id="{AAAAAAAA-0000-4000-8000-000000000003}" done="1"><text>Formula checked.</text></threadedComment></ThreadedComments>`
  const legacy = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<comments xmlns="${MAIN}"><authors><author>tc={AAAAAAAA-0000-4000-8000-000000000001}</author><author>tc={AAAAAAAA-0000-4000-8000-000000000003}</author><author>Old Note Author</author></authors><commentList><comment ref="B1" authorId="0" shapeId="0"><text><t>[Threaded comment] Is this price final?</t></text></comment><comment ref="B3" authorId="1" shapeId="0"><text><t>[Threaded comment] Formula checked.</t></text></comment><comment ref="A2" authorId="2" shapeId="0"><text><r><rPr><b/><sz val="9"/></rPr><t>Old Note Author:</t></r><r><rPr><sz val="9"/></rPr><t xml:space="preserve">
A plain note</t></r></text></comment></commentList></comments>`
  zip.file('xl/persons/person.xml', persons)
  zip.file('xl/threadedComments/threadedComment1.xml', threads)
  zip.file('xl/comments1.xml', legacy)
  await addOverride(zip, '/xl/persons/person.xml', 'application/vnd.ms-excel.person+xml')
  await addOverride(zip, '/xl/threadedComments/threadedComment1.xml', 'application/vnd.ms-excel.threadedcomments+xml')
  await addOverride(zip, '/xl/comments1.xml', 'application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml')
  await addRel(zip, 'xl/_rels/workbook.xml.rels', 'http://schemas.microsoft.com/office/2017/10/relationships/person', 'persons/person.xml')
  await addRel(zip, 'xl/worksheets/_rels/sheet1.xml.rels', 'http://schemas.microsoft.com/office/2017/10/relationships/threadedComment', '../threadedComments/threadedComment1.xml')
  await addRel(zip, 'xl/worksheets/_rels/sheet1.xml.rels', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments', '../comments1.xml')
  await save(zip, 'threaded-comments.xlsx')
}

/**
 * Office 2016 charts (chartEx parts): waterfall with a total, funnel, histogram with a
 * bin count, Pareto, box & whisker over two columns, treemap. Each sits in the drawing
 * inside mc:AlternateContent, as Excel writes it, with the fallback text box.
 */
async function chartEx() {
  const zip = await load('chartex-base.xlsx')
  const CX = 'http://schemas.microsoft.com/office/drawing/2014/chartex'
  const pts = (values) => values.map((v, i) => `<cx:pt idx="${i}">${v}</cx:pt>`).join('')
  const steps = ['Start', 'Sales', 'Costs', 'Tax', 'Other', 'End']
  const cat = `<cx:strDim type="cat"><cx:f>Data!$A$2:$A$7</cx:f><cx:lvl ptCount="6">${pts(steps)}</cx:lvl></cx:strDim>`
  const num = (col, values, type = 'val') => `<cx:numDim type="${type}"><cx:f>Data!$${col}$2:$${col}$7</cx:f><cx:lvl ptCount="6" formatCode="General">${pts(values)}</cx:lvl></cx:numDim>`
  const amounts = [100, 40, -25, -10, 5, 110]
  const a = [3, 5, 4, 8, 6, 7]
  const b = [7, 8, 9, 6, 5, 10]
  const tx = (col, name) => `<cx:tx><cx:txData><cx:f>Data!$${col}$1</cx:f><cx:v>${name}</cx:v></cx:txData></cx:tx>`
  const space = (data, title, series, axes, legend = '') => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cx:chartSpace xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:cx="${CX}"><cx:chartData>${data}</cx:chartData><cx:chart><cx:title pos="t" align="ctr" overlay="0"><cx:tx><cx:txData><cx:v>${title}</cx:v></cx:txData></cx:tx></cx:title><cx:plotArea><cx:plotAreaRegion>${series}</cx:plotAreaRegion>${axes}</cx:plotArea>${legend}</cx:chart></cx:chartSpace>`
  const xy = '<cx:axis id="0"><cx:catScaling gapWidth="0.5"/><cx:tickLabels/></cx:axis><cx:axis id="1"><cx:valScaling/><cx:majorGridlines/><cx:tickLabels/></cx:axis>'
  const charts = [
    ['Bridge', space(`<cx:data id="0">${cat}${num('B', amounts)}</cx:data>`, 'Bridge',
      `<cx:series layoutId="waterfall" uniqueId="{10000000-0000-4000-8000-000000000001}">${tx('B', 'Amount')}<cx:dataLabels pos="outEnd"><cx:visibility seriesName="0" categoryName="0" value="1"/></cx:dataLabels><cx:dataId val="0"/><cx:layoutPr><cx:subtotals><cx:idx val="5"/></cx:subtotals></cx:layoutPr></cx:series>`, xy), 'cx1'],
    ['Pipeline', space(`<cx:data id="0">${cat}${num('C', a)}</cx:data>`, 'Pipeline',
      `<cx:series layoutId="funnel" uniqueId="{10000000-0000-4000-8000-000000000002}">${tx('C', 'Scores A')}<cx:dataId val="0"/></cx:series>`, '<cx:axis id="0"><cx:catScaling gapWidth="0.06"/><cx:tickLabels/></cx:axis>'), 'cx2'],
    ['Spread', space(`<cx:data id="0">${num('C', a)}</cx:data>`, 'Spread',
      `<cx:series layoutId="clusteredColumn" uniqueId="{10000000-0000-4000-8000-000000000003}">${tx('C', 'Scores A')}<cx:dataId val="0"/><cx:layoutPr><cx:binning intervalClosed="r"><cx:binCount val="3"/></cx:binning></cx:layoutPr></cx:series>`, xy), 'cx1'],
    ['Pareto', space(`<cx:data id="0">${cat}${num('D', b)}</cx:data>`, 'Pareto',
      `<cx:series layoutId="clusteredColumn" uniqueId="{10000000-0000-4000-8000-000000000004}">${tx('D', 'Scores B')}<cx:dataId val="0"/><cx:layoutPr><cx:aggregation/></cx:layoutPr><cx:axisId val="1"/></cx:series><cx:series layoutId="paretoLine" ownerIdx="0" uniqueId="{10000000-0000-4000-8000-000000000005}"><cx:axisId val="2"/></cx:series>`,
      `${xy}<cx:axis id="2"><cx:valScaling max="1" min="0"/><cx:units unit="percentage"/><cx:tickLabels/></cx:axis>`), 'cx1'],
    ['Boxes', space(`<cx:data id="0">${num('C', a)}</cx:data><cx:data id="1">${num('D', b)}</cx:data>`, 'Boxes',
      `<cx:series layoutId="boxWhisker" uniqueId="{10000000-0000-4000-8000-000000000006}">${tx('C', 'Scores A')}<cx:dataId val="0"/><cx:layoutPr><cx:visibility meanLine="0" meanMarker="1" nonoutliers="0" outliers="1"/><cx:statistics quartileMethod="inclusive"/></cx:layoutPr></cx:series><cx:series layoutId="boxWhisker" uniqueId="{10000000-0000-4000-8000-000000000007}">${tx('D', 'Scores B')}<cx:dataId val="1"/><cx:layoutPr><cx:visibility meanLine="0" meanMarker="1" nonoutliers="0" outliers="1"/><cx:statistics quartileMethod="inclusive"/></cx:layoutPr></cx:series>`, xy, '<cx:legend pos="b" align="ctr" overlay="0"/>'), 'cx1'],
    ['Blocks', space(`<cx:data id="0">${cat}${num('C', a, 'size')}</cx:data>`, 'Blocks',
      `<cx:series layoutId="treemap" uniqueId="{10000000-0000-4000-8000-000000000008}">${tx('C', 'Scores A')}<cx:dataId val="0"/><cx:layoutPr><cx:parentLabelLayout val="overlapping"/></cx:layoutPr></cx:series>`, ''), 'cx1'],
  ]
  const anchors = []
  for (const [i, [name, xml, requires]] of charts.entries()) {
    const n = i + 1
    zip.file(`xl/charts/chartEx${n}.xml`, xml)
    await addOverride(zip, `/xl/charts/chartEx${n}.xml`, 'application/vnd.ms-office.chartex+xml')
    const rid = await addRel(zip, 'xl/drawings/_rels/drawing1.xml.rels', 'http://schemas.microsoft.com/office/2014/relationships/chartEx', `../charts/chartEx${n}.xml`)
    const ns = requires === 'cx1' ? 'http://schemas.microsoft.com/office/drawing/2015/9/8/chartex' : 'http://schemas.microsoft.com/office/drawing/2015/10/21/chartex'
    const row = 1 + Math.floor(i / 2) * 16
    const col = 5 + (i % 2) * 8
    anchors.push(`<xdr:twoCellAnchor><xdr:from><xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>${col + 7}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row + 15}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:${requires}="${ns}" Requires="${requires}"><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${n + 1}" name="${name}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="${CX}"><cx:chart xmlns:cx="${CX}" r:id="${rid}"/></a:graphicData></a:graphic></xdr:graphicFrame></mc:Choice><mc:Fallback><xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="0" name=""/><xdr:cNvSpPr><a:spLocks noTextEdit="1"/></xdr:cNvSpPr></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="4572000" cy="2743200"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr><xdr:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>This chart isn't available in your version of Excel.</a:t></a:r></a:p></xdr:txBody></xdr:sp></mc:Fallback></mc:AlternateContent><xdr:clientData/></xdr:twoCellAnchor>`)
  }
  zip.file('xl/drawings/drawing1.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">${anchors.join('')}</xdr:wsDr>`)
  await addOverride(zip, '/xl/drawings/drawing1.xml', 'application/vnd.openxmlformats-officedocument.drawing+xml')
  const drawingRel = await addRel(zip, 'xl/worksheets/_rels/sheet1.xml.rels', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing', '../drawings/drawing1.xml')
  await edit(zip, 'xl/worksheets/sheet1.xml', (xml) => xml.replace('</worksheet>', `<drawing xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="${drawingRel}"/></worksheet>`))
  await save(zip, 'chartex.xlsx')
}

/**
 * What-if and leftovers as Excel writes them: a one-variable data table ({=TABLE(,B1)}),
 * two scenarios, a watched cell, a sparkline group and a link to another workbook.
 */
async function whatIfExcel() {
  const zip = await load('what-if.xlsx')
  const t = (text) => `<is><t>${text}</t></is>`
  const sheetData = '<sheetData>'
    + `<row r="1"><c r="A1" t="inlineStr">${t('Price')}</c><c r="B1"><v>10</v></c><c r="E1"><f>B3</f><v>1000</v></c></row>`
    + `<row r="2"><c r="A2" t="inlineStr">${t('Units')}</c><c r="B2"><v>100</v></c><c r="D2"><v>8</v></c><c r="E2"><f t="dataTable" ref="E2:E4" dt2D="0" dtr="0" r1="B1"/><v>800</v></c></row>`
    + `<row r="3"><c r="A3" t="inlineStr">${t('Revenue')}</c><c r="B3"><f>B1*B2</f><v>1000</v></c><c r="D3"><v>10</v></c><c r="E3"><v>1000</v></c></row>`
    + '<row r="4"><c r="D4"><v>12</v></c><c r="E4"><v>1200</v></c><c r="F4"><f>[1]Rates!$A$1</f><v>0.05</v></c></row>'
    + '</sheetData>'
  const scenarios = '<scenarios current="0" show="0" sqref="B1"><scenario name="High price" count="1" user="Ana" comment="Optimistic"><inputCells r="B1" val="12"/></scenario><scenario name="Low price" count="1"><inputCells r="B1" val="8"/></scenario></scenarios>'
  const watches = '<cellWatches><cellWatch r="B3"/></cellWatches>'
  const sparklines = '<extLst><ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:sparklineGroups xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:sparklineGroup displayEmptyCellsAs="gap"><x14:colorSeries rgb="FF376092"/><x14:sparklines><x14:sparkline><xm:f>Plan!D2:D4</xm:f><xm:sqref>G2</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext></extLst>'
  await edit(zip, 'xl/worksheets/sheet1.xml', (xml) => xml
    .replace(/<sheetData>[\s\S]*<\/sheetData>/, `${sheetData}${scenarios}`)
    .replace('</worksheet>', `${watches}${sparklines}</worksheet>`))
  zip.file('xl/externalLinks/externalLink1.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<externalLink xmlns="${MAIN}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><externalBook r:id="rId1"><sheetNames><sheetName val="Rates"/></sheetNames><sheetDataSet><sheetData sheetId="0"><row r="1"><cell r="A1"><v>0.05</v></cell></row></sheetData></sheetDataSet></externalBook></externalLink>`)
  zip.file('xl/externalLinks/_rels/externalLink1.xml.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" Target="rates.xlsx" TargetMode="External"/></Relationships>')
  await addOverride(zip, '/xl/externalLinks/externalLink1.xml', 'application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml')
  const rid = await addRel(zip, 'xl/_rels/workbook.xml.rels', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink', 'externalLinks/externalLink1.xml')
  await edit(zip, 'xl/workbook.xml', (xml) => xml.replace('</sheets>', `</sheets><externalReferences><externalReference xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="${rid}"/></externalReferences>`))
  await save(zip, 'what-if-excel.xlsx')
}

/**
 * .xls (BIFF8), .ods and .xlsb versions of one small workbook, written with SheetJS
 * (no other writer for these formats is installed here; the same library reads them,
 * so these test the conversion path, not SheetJS's own reader).
 */
async function legacyFormats() {
  const XLSX = await import('xlsx')
  const ws = XLSX.utils.aoa_to_sheet([
    ['Item', 'Qty', 'Price', 'Total'],
    ['Apples', 3, 0.5, null],
    ['Pears', 4, 0.75, null],
    ['Sum', null, null, null],
  ])
  ws.D2 = { t: 'n', f: 'B2*C2', v: 1.5 }
  ws.D3 = { t: 'n', f: 'B3*C3', v: 3 }
  ws.D4 = { t: 'n', f: 'SUM(D2:D3)', v: 4.5 }
  ws.C2.z = '0.00'
  ws['!merges'] = [{ s: { r: 5, c: 0 }, e: { r: 5, c: 2 } }]
  ws.A6 = { t: 's', v: 'Merged note' }
  ws['!ref'] = 'A1:D6'
  ws['!cols'] = [{ wch: 14 }]
  ws.A2.c = [{ a: 'Ana', t: 'Fresh stock' }]
  const book = XLSX.utils.book_new()
  XLSX.utils.book_append_sheet(book, ws, 'Stock')
  XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet([['Second sheet', 42]]), 'Other')
  book.Workbook = { Names: [{ Name: 'Prices', Ref: 'Stock!$C$2:$C$3' }] }
  for (const [type, ext] of [['biff8', 'xls'], ['ods', 'ods'], ['xlsb', 'xlsb']]) {
    const bytes = XLSX.write(book, { type: 'buffer', bookType: type })
    writeFileSync(join(OUT, `legacy.${ext}`), bytes)
    console.log(`legacy.${ext}: ${bytes.length} bytes`)
  }
}

await threadedComments()
await chartEx()
await whatIfExcel()
await legacyFormats()
