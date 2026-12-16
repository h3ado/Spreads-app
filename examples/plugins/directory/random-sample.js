// Random sample: a directory example plugin for Spreadsheet App (docs/plugins.md).
// A panel that copies a random sample of the selected rows to a new sheet (a seed makes it
// repeatable), and =RANDOMSAMPLE.SEEDED(seed, n) for repeatable random numbers.

/** Mulberry32: a small, fast seeded generator (0 ≤ x < 1). */
function generator(seed) {
  let a = (Number(seed) >>> 0) || 0x9e3779b9
  return () => {
    a = (a + 0x6d2b79f5) >>> 0
    let t = a
    t = Math.imul(t ^ (t >>> 15), t | 1)
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61)
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296
  }
}

/** n distinct indices from 0..count-1 (partial Fisher–Yates), in their original order. */
function sampleIndices(count, n, random) {
  const pool = Array.from({ length: count }, (_, i) => i)
  const take = Math.min(n, count)
  for (let i = 0; i < take; i++) {
    const j = i + Math.floor(random() * (count - i))
    const t = pool[i]
    pool[i] = pool[j]
    pool[j] = t
  }
  return pool.slice(0, take).sort((a, b) => a - b)
}

// =RANDOMSAMPLE.SEEDED(42, 5): five repeatable random numbers (spills down).
plugin.registerFunction('SEEDED', (seed, n) => {
  const count = Math.max(1, Math.min(10000, Math.floor(Number(n ?? 1))))
  const random = generator(seed)
  return Array.from({ length: count }, () => [random()])
})

function panelUi(values, message) {
  return {
    body: [
      { type: 'text', text: 'Select the rows to sample from (with their header row if they have one).', tone: 'muted' },
      { type: 'row', children: [
        { type: 'number', id: 'size', label: 'Sample size', value: values.size, min: 1, max: 100000, step: 1 },
        { type: 'number', id: 'seed', label: 'Seed (optional)', value: values.seed },
      ] },
      { type: 'select', id: 'header', label: 'First row', value: values.header, options: [{ value: 'header', label: 'Is a header (kept)' }, { value: 'data', label: 'Is data' }] },
      { type: 'button', id: 'sample', label: 'Sample to a new sheet', variant: 'primary' },
      ...(message ? [{ type: 'text', text: message.text, tone: message.tone }] : []),
    ],
  }
}

function read(values) {
  const size = typeof values.size === 'number' && values.size >= 1 ? Math.floor(values.size) : 10
  const seed = typeof values.seed === 'number' && Number.isFinite(values.seed) ? values.seed : null
  return { size, seed, header: values.header === 'data' ? 'data' : 'header' }
}

async function sample(workbook, options) {
  const range = workbook.getSelectedRange()
  const [address, rows] = await Promise.all([range.getAddress(), range.getValues()])
  const header = options.header === 'header' ? rows.slice(0, 1) : []
  const data = options.header === 'header' ? rows.slice(1) : rows
  if (!data.length) return { text: 'Select at least one row of data first.', tone: 'error' }
  const seed = options.seed ?? Math.floor(Math.random() * 2 ** 31)
  const picked = sampleIndices(data.length, options.size, generator(seed)).map((i) => data[i])
  const table = [...header, ...picked].map((row) => row.map((cell) => (typeof cell === 'string' && cell.startsWith('=') ? `'${cell}` : cell)))
  let name = `Sample ${picked.length}`
  for (let k = 2; await workbook.hasWorksheet(name); k++) name = `Sample ${picked.length} (${k})`
  const sheet = workbook.addWorksheet(name)
  await sheet.getRange('A1').getResizedRange(table.length - 1, table[0].length - 1).setValues(table)
  if (header.length) await sheet.getRange('A1').getResizedRange(0, table[0].length - 1).setFormat({ bold: true })
  return { text: `${picked.length} of ${data.length} rows from ${address} copied to “${name}” (seed ${seed}).`, tone: 'success' }
}

plugin.onPanel('sample', {
  open: async ({ panel }) => panel.show(panelUi({ size: 10, seed: null, header: 'header' })),
  event: async (event, { workbook, panel }) => {
    const options = read(event.values)
    const message = event.id === 'sample' ? await sample(workbook, options) : null
    panel.show(panelUi(options, message))
  },
})
