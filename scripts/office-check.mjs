/**
 * Writes the presentation-output check files (src/present) into a folder, to open
 * in real PowerPoint and Word and look at: every file is built by the app's own
 * writers from sample content, so what Office shows is what an Export produces.
 * Never opens Office itself.
 *
 * Usage: node scripts/office-check.mjs <output-folder>
 * A CHECKLIST.txt in the folder says what each file should show.
 */
import { mkdirSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { dirname, join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { deflateSync } from 'node:zlib'
import { createServer } from 'vite'

const root = resolve(dirname(fileURLToPath(import.meta.url)), '..')
const out = process.argv[2]
if (!out) {
  console.error('Usage: node scripts/office-check.mjs <output-folder>')
  process.exit(1)
}
mkdirSync(out, { recursive: true })

const server = await createServer({ root, cacheDir: join(tmpdir(), 'spreadsheet-office-check-vite'), logLevel: 'error', server: { middlewareMode: true, hmr: false }, appType: 'custom', optimizeDeps: { noDiscovery: true } })
const pptx = await server.ssrLoadModule('/src/present/pptx.ts')
const docx = await server.ssrLoadModule('/src/present/docx.ts')
const model = await server.ssrLoadModule('/src/present/model.ts')
const boardpack = await server.ssrLoadModule('/src/present/boardpack.ts')
const pdf = await server.ssrLoadModule('/src/print/pdf.ts')

// ---- a small bar chart as a real PNG (no canvas in Node: RGBA rows + zlib)
const CRC = Array.from({ length: 256 }, (_v, n) => {
  let c = n
  for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1
  return c >>> 0
})
const crc32 = (bytes) => {
  let c = 0xffffffff
  for (const b of bytes) c = CRC[(c ^ b) & 255] ^ (c >>> 8)
  return (c ^ 0xffffffff) >>> 0
}
function chunk(type, data) {
  const head = Buffer.alloc(8)
  head.writeUInt32BE(data.length, 0)
  head.write(type, 4, 'ascii')
  const crc = Buffer.alloc(4)
  crc.writeUInt32BE(crc32(Buffer.concat([Buffer.from(type, 'ascii'), data])), 0)
  return Buffer.concat([head, data, crc])
}
function barChartPng(width, height, values) {
  const raw = Buffer.alloc((width * 4 + 1) * height, 255)
  const max = Math.max(...values)
  const bar = Math.floor(width / (values.length * 1.5))
  for (let y = 0; y < height; y++) {
    raw[y * (width * 4 + 1)] = 0
    for (let x = 0; x < width; x++) {
      const i = y * (width * 4 + 1) + 1 + x * 4
      const slot = Math.floor((x - bar / 2) / (bar * 1.5))
      const inBar = slot >= 0 && slot < values.length && (x - bar / 2) % (bar * 1.5) < bar && height - y < (values[slot] / max) * (height - 20)
      const axis = y === height - 2
      if (inBar) raw.set([68, 114, 196, 255], i)
      else if (axis) raw.set([90, 90, 90, 255], i)
    }
  }
  const ihdr = Buffer.alloc(13)
  ihdr.writeUInt32BE(width, 0)
  ihdr.writeUInt32BE(height, 4)
  ihdr.set([8, 6, 0, 0, 0], 8)
  return new Uint8Array(Buffer.concat([Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]), chunk('IHDR', ihdr), chunk('IDAT', deflateSync(raw)), chunk('IEND', Buffer.alloc(0))]))
}
const chartPng = barChartPng(1200, 640, [42, 55, 61, 70, 66])
const chartBlock = { type: 'image', png: chartPng, width: 450, height: 240, alt: 'Chart: Revenue by quarter' }

// ---- sample content
const thin = { style: 1, color: '#000000' }
const table = {
  header: true,
  widths: [150, 70, 70, 70],
  rows: [
    [{ text: 'USD 000s', kind: 'text', bold: true, fill: '#D9E1F2', borders: { bottom: thin } }, ...['FY24', 'FY25', 'FY26E'].map((t) => ({ text: t, kind: 'text', bold: true, fill: '#D9E1F2', align: 'right', borders: { bottom: thin } }))],
    [{ text: 'Revenue', kind: 'text' }, { text: '1,235', kind: 'number' }, { text: '1,410', kind: 'number' }, { text: '1.6M', kind: 'number' }],
    [{ text: 'Cost of sales', kind: 'text' }, { text: '(512)', kind: 'number', color: '#C00000' }, { text: '(588)', kind: 'number', color: '#C00000' }, { text: '(0.6M)', kind: 'number', color: '#C00000' }],
    [{ text: 'Merged note across two columns and two rows', kind: 'text', italic: true, colSpan: 2, rowSpan: 2, fill: '#FFF2CC' }, { text: '', kind: 'empty', covered: true }, { text: '+5.3%', kind: 'number' }, { text: '8.5x', kind: 'number' }],
    [{ text: '', kind: 'empty', covered: true }, { text: '', kind: 'empty', covered: true }, { text: '25 bps', kind: 'number' }, { text: 'EUR 1,234.50', kind: 'number' }],
    [{ text: 'Gross profit total', kind: 'text', bold: true, borders: { top: thin, bottom: { style: 7, color: '#000000' } } }, ...['723', '822', '1.0M'].map((t) => ({ text: t, kind: 'number', bold: true, borders: { top: thin, bottom: { style: 7, color: '#000000' } } }))],
    [{ text: '<img src=x onerror=alert(1)> & "quotes" — must show as plain text', kind: 'text', colSpan: 4 }, { text: '', kind: 'empty', covered: true }, { text: '', kind: 'empty', covered: true }, { text: '', kind: 'empty', covered: true }],
  ],
}
const date = new Date(Date.UTC(2026, 11, 15))
const selectionDoc = { title: 'P&L A1:D7', date, sections: [{ title: 'P&L A1:D7', blocks: [{ type: 'table', table }] }] }
const chartDoc = { title: 'Revenue by quarter', date, sections: [{ title: 'Revenue by quarter', blocks: [chartBlock] }] }
const longRows = Array.from({ length: 45 }, (_v, i) => [{ text: `Account ${i + 1}`, kind: 'text' }, { text: `${(i + 1) * 37},000`, kind: 'number' }, { text: i % 3 ? `(${i * 4})` : '-', kind: 'number' }, { text: `${(i * 1.7).toFixed(1)}%`, kind: 'number' }])
const notebook = {
  title: 'Q4 Board Update',
  workbook: 'Model.sheet',
  date,
  blocks: [
    { block: { id: 't0', type: 'text', text: 'This pack summarises the quarter. Values are as of the export.' }, result: { kind: 'text', values: [] } },
    { block: { id: 't1', type: 'text', text: '# Highlights\n\nRevenue grew **{{=A1}}** year on year.\n\n- Margin up 2 points\n- Cash ahead of plan' }, result: { kind: 'text', values: [{ text: '14.2%', kind: 'number' }] } },
    { block: { id: 'f1', type: 'formula', formula: '=EBITDA', label: 'EBITDA', format: '' }, result: { kind: 'value', value: { text: '$4.2M', kind: 'number' } } },
    { block: { id: 't2', type: 'text', text: '# Financials\n\nThe income statement and a long trial balance that continues across slides.' }, result: { kind: 'text', values: [] } },
    { block: { id: 'r1', type: 'range', ref: 'P&L!A1:D7', title: 'Income statement', maxRows: 25 }, result: { kind: 'table', table: { source: 'P&L!A1:D7', header: true, columns: 4, totalRows: 7, rows: table.rows.map((row) => row.filter((c) => !c.covered).map((c) => ({ text: c.text, kind: c.kind === 'empty' ? 'empty' : c.kind, bold: c.bold, fill: c.fill, color: c.color }))).map((row) => [...row, ...Array(4 - row.length).fill({ text: '', kind: 'empty' })]) } } },
    { block: { id: 'r2', type: 'range', ref: 'TB!A1:D46', title: 'Trial balance', maxRows: 100 }, result: { kind: 'table', table: { source: 'TB!A1:D46', header: true, columns: 4, totalRows: 46, rows: [[{ text: 'Account', kind: 'text' }, { text: 'Debit', kind: 'text' }, { text: 'Credit', kind: 'text' }, { text: 'Share', kind: 'text' }], ...longRows] } } },
    { block: { id: 't3', type: 'text', text: '# Outlook\n\nGuidance unchanged.' }, result: { kind: 'text', values: [] } },
    { block: { id: 'c1', type: 'chart', chartId: '', ref: 'A1:B5', chartType: 'column', title: 'Revenue by quarter', height: 320 }, result: undefined, image: `data:image/png;base64,${Buffer.from(chartPng).toString('base64')}` },
  ],
}
const notebookDoc = model.notebookDocument(notebook)

const checklist = []
function write(file, bytes, expect) {
  writeFileSync(join(out, file), bytes)
  checklist.push(`${file}\n${expect.map((line) => `  - ${line}`).join('\n')}\n`)
  console.log(`${file}: ${bytes.length} bytes`)
}

write('01-selection-table.pptx', await pptx.buildPptx(selectionDoc), [
  'Opens in PowerPoint with no repair prompt; one 16:9 slide titled "P&L A1:D7".',
  'The table is a native PowerPoint table (click a cell: Table Design/Layout tabs appear), not a picture.',
  'Header row bold on light blue with a rule under it; negatives red in parentheses; numbers right-aligned.',
  '"Merged note…" spans two columns and two rows (yellow); +5.3%, 8.5x, 25 bps, EUR 1,234.50 show as typed.',
  'Gross profit total row: rule above, double rule below.',
  'Last row shows the literal text <img src=x onerror=alert(1)> & "quotes" — nothing else.',
])
write('02-chart.pptx', await pptx.buildPptx(chartDoc), [
  'One slide titled "Revenue by quarter" with a bar-chart picture (five blue bars), centred, not stretched.',
  'Right-click the picture › View Alt Text: "Chart: Revenue by quarter".',
])
write('03-notebook.pptx', await pptx.buildPptx(notebookDoc, { cover: true }), [
  'Slide 1: title slide "Q4 Board Update" with "Model.sheet" and "December 15, 2026" in the subtitle.',
  'Then one slide per section: "Q4 Board Update" (opening text), "Highlights" (text with 14.2% bold, two bullets, EBITDA $4.2M), "Financials" (text + income statement table), continued as "Financials (cont.)" slides for the trial balance with the header row repeated, "Outlook" (text + chart picture).',
  'No text or table runs off the bottom of a slide.',
])
write('04-selection-table.docx', await docx.buildDocx(selectionDoc), [
  'Opens in Word with no repair prompt; heading "P&L A1:D7" then the same table as 01 as a Word table.',
  'Merged cell spans two columns and two rows; double bottom border on the total row; header shading light blue.',
  'Footer: "P&L A1:D7" on the left and "Page 1 of 1" on the right.',
])
write('05-notebook.docx', await docx.buildDocx(notebookDoc), [
  'Heading "Q4 Board Update", then section headings Highlights / Financials / Outlook with their text, bullets, EBITDA, tables and the chart picture.',
  'The trial balance table repeats its header row on each new page (Table Properties › Row › Repeat as header row is ticked).',
  'Footer "Model.sheet … Page X of Y" on every page.',
])
write('06-board-pack.docx', await docx.buildDocx({ ...notebookDoc, title: 'Board Pack — Q4 2026', subtitle: 'Prepared for the December meeting', company: 'Acme Holdings Ltd' }, { boardPack: true, confidential: true }), [
  'Page 1: cover with title, subtitle, company and date; no header or footer on it.',
  'Page 2: "Contents" listing the four sections. Click into it and press F9 (Update entire table): page numbers appear.',
  'Each section starts on a new page; "CONFIDENTIAL" in red in every header except the cover; "Page X of Y" in every footer except the cover.',
])
const pack = boardpack.boardPackPages(notebook, { title: 'Board Pack — Q4 2026', subtitle: 'Prepared for the December meeting', company: 'Acme Holdings Ltd', date, confidential: true })
write('07-board-pack.pdf', await pdf.writePdf(pack.pages, { title: 'Board Pack — Q4 2026', date }), [
  `${pack.pages.length} pages: cover, contents, then the sections.`,
  `Contents page numbers: ${pack.toc.map((e) => `${e.title} p.${e.page}`).join(', ')} — each matches the page the section starts on.`,
  '"Page X of Y" bottom right and "CONFIDENTIAL" at the top of every page but the cover.',
  'This file is a PDF: open it in Preview or Acrobat (not an Office check, kept here so the pack can be compared with 06).',
])

writeFileSync(join(out, 'CHECKLIST.txt'), `Presentation output check files (scripts/office-check.mjs), written ${new Date().toISOString()}.
Open each .pptx in PowerPoint and each .docx in Word. A repair prompt ("PowerPoint found a problem with content" / "Word found unreadable content") is a failure: note the file.

${checklist.join('\n')}`)
await server.close()
console.log(`Wrote ${checklist.length} files and CHECKLIST.txt to ${out}`)
