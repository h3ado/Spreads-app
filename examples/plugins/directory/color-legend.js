// Cell colour legend: a directory example plugin for Spreadsheet App (docs/plugins.md).
// A panel that finds the fill colours used in the selection, lets you name each one, and writes
// a legend (a filled swatch cell, its name and how many cells use it) next to the selection.

const MAX_CELLS = 2000

async function scan(workbook) {
  const range = workbook.getSelectedRange()
  const [address, rowCount, columnCount] = await Promise.all([range.getAddress(), range.getRowCount(), range.getColumnCount()])
  const rows = Math.min(rowCount, Math.max(1, Math.floor(MAX_CELLS / Math.max(1, columnCount))))
  const counts = new Map()
  const reads = []
  for (let r = 0; r < rows; r++) for (let c = 0; c < columnCount; c++) reads.push(range.getCell(r, c).getFormat())
  for (const format of await Promise.all(reads)) {
    if (!format.fill) continue
    const key = format.fill.toLowerCase()
    counts.set(key, (counts.get(key) ?? 0) + 1)
  }
  const colours = [...counts.entries()].sort((a, b) => b[1] - a[1]).slice(0, 30).map(([fill, count]) => ({ fill, count }))
  return { address, colours, truncated: rows < rowCount, columnCount, rowCount }
}

function panelUi(found, labels, message) {
  const body = [{ type: 'button', id: 'scan', label: 'Scan the selection', variant: found ? 'default' : 'primary' }]
  if (found) {
    if (!found.colours.length) body.push({ type: 'text', text: `No filled cells in ${found.address}.`, tone: 'muted' })
    else {
      body.push({ type: 'text', text: `${found.colours.length} fill colour(s) in ${found.address}${found.truncated ? ` (first ${MAX_CELLS} cells)` : ''}:` })
      body.push({ type: 'table', caption: 'Colours', columns: ['Colour', 'Cells'], rows: found.colours.map((c) => [c.fill, c.count]) })
      found.colours.forEach((c, i) => body.push({ type: 'input', id: `label${i}`, label: `Name for ${c.fill}`, value: labels[i] ?? '', placeholder: 'e.g. Input, Check, Estimate' }))
      body.push({ type: 'button', id: 'insert', label: 'Insert legend to the right', variant: 'primary' })
    }
  } else body.push({ type: 'text', text: 'Select a range with coloured cells, then scan it.', tone: 'muted' })
  if (message) body.push({ type: 'text', text: message.text, tone: message.tone })
  return { body }
}

let last = null

async function insertLegend(workbook, labels) {
  if (!last || !last.colours.length) return { text: 'Scan a selection first.', tone: 'error' }
  const range = workbook.getSelectedRange()
  // Two columns to the right of the selection, starting at its top row.
  const start = range.getCell(0, 0).getOffsetRange(0, last.columnCount + 1)
  const table = [['Colour', 'Meaning', 'Cells'], ...last.colours.map((c, i) => ['', labels[i] || c.fill, c.count])]
  const target = start.getResizedRange(table.length - 1, 2)
  await target.setValues(table.map((row) => row.map((v) => (typeof v === 'string' && v.startsWith('=') ? `'${v}` : v))))
  await start.getResizedRange(0, 2).setFormat({ bold: true })
  for (let i = 0; i < last.colours.length; i++) await start.getOffsetRange(i + 1, 0).setFormat({ fill: last.colours[i].fill })
  return { text: `Legend written to ${await target.getAddress()}.`, tone: 'success' }
}

const labelsFrom = (values) => (last ? last.colours.map((_, i) => String(values[`label${i}`] ?? '').slice(0, 80)) : [])

plugin.onPanel('legend', {
  open: async ({ panel }) => {
    last = null
    panel.show(panelUi(null, []))
  },
  event: async (event, { workbook, panel }) => {
    if (event.id === 'scan') {
      last = await scan(workbook)
      return panel.show(panelUi(last, []))
    }
    const labels = labelsFrom(event.values)
    const message = event.id === 'insert' ? await insertLegend(workbook, labels) : null
    panel.show(panelUi(last, labels, message))
  },
})
