// JSON to table: a directory example plugin for Spreadsheet App (docs/plugins.md).
// Paste JSON into the panel, preview it as a table, and write it at the active cell; and
// =JSONTABLE.GET(json, path) to read one value out of JSON text in a cell.

const MAX_ROWS = 5000
const MAX_COLUMNS = 200

/** Flattens an object into dotted keys: {a:{b:1}} → {"a.b": 1}; arrays become JSON text. */
function flatten(value, prefix, out) {
  if (value !== null && typeof value === 'object' && !Array.isArray(value)) {
    const keys = Object.keys(value)
    if (!keys.length && prefix) out[prefix] = ''
    for (const key of keys) flatten(value[key], prefix ? `${prefix}.${key}` : key, out)
  } else if (Array.isArray(value)) out[prefix || 'value'] = JSON.stringify(value)
  else out[prefix || 'value'] = value
  return out
}

const cellOf = (v) => {
  if (v === null || v === undefined) return ''
  if (typeof v === 'number') return Number.isFinite(v) ? v : String(v)
  if (typeof v === 'boolean') return v
  const text = typeof v === 'string' ? v : JSON.stringify(v)
  // Text that looks like a formula stays text.
  return text.startsWith('=') ? `'${text}` : text.slice(0, 32000)
}

/** JSON text → rows (header first), or throws a message. */
function toTable(text) {
  let data
  try {
    data = JSON.parse(text)
  } catch (error) {
    throw new Error(`Not valid JSON: ${error.message}`)
  }
  // {"items": [...]} → the first array property.
  if (data && typeof data === 'object' && !Array.isArray(data)) {
    const inner = Object.values(data).find((v) => Array.isArray(v) && v.length && typeof v[0] === 'object')
    data = inner ?? [data]
  }
  if (!Array.isArray(data)) data = [data]
  if (!data.length) throw new Error('The JSON holds no rows.')
  if (data.length > MAX_ROWS) throw new Error(`More than ${MAX_ROWS} rows.`)
  if (data.every((row) => Array.isArray(row))) {
    const width = Math.max(...data.map((row) => row.length))
    if (width > MAX_COLUMNS) throw new Error(`More than ${MAX_COLUMNS} columns.`)
    return data.map((row) => Array.from({ length: width }, (_, i) => cellOf(row[i])))
  }
  const flat = data.map((row) => flatten(row, '', {}))
  const columns = []
  const seen = new Set()
  for (const row of flat) for (const key of Object.keys(row)) if (!seen.has(key)) {
    seen.add(key)
    columns.push(key)
  }
  if (columns.length > MAX_COLUMNS) throw new Error(`More than ${MAX_COLUMNS} columns.`)
  return [columns, ...flat.map((row) => columns.map((key) => cellOf(row[key])))]
}

/** Reads a path such as "items[0].name" or "a.b.c" out of parsed JSON. */
function at(data, path) {
  let value = data
  for (const part of String(path ?? '').match(/[^.[\]]+/g) ?? []) {
    if (value === null || typeof value !== 'object') return undefined
    value = value[/^\d+$/.test(part) && Array.isArray(value) ? Number(part) : part]
  }
  return value
}

// =JSONTABLE.GET(A1, "items[0].price")
plugin.registerFunction('GET', (json, path) => {
  const value = at(JSON.parse(String(json ?? '')), path)
  if (value === undefined) throw new Error('Nothing at that path.')
  return cellOf(value)
})

const EXAMPLE = '[{"name": "Ada", "role": "Engineer", "team": {"name": "Core"}}, {"name": "Grace", "role": "Admiral", "team": {"name": "Navy"}}]'

function panelUi(text, preview, message) {
  const body = [
    { type: 'input', id: 'json', label: 'JSON', value: text, placeholder: '[{"name": "Ada", "role": "Engineer"}]', multiline: true },
    { type: 'row', children: [
      { type: 'button', id: 'preview', label: 'Preview' },
      { type: 'button', id: 'insert', label: 'Insert at the active cell', variant: 'primary' },
    ] },
    { type: 'text', text: 'An array of objects becomes one row per object (nested keys as "a.b"); an array of arrays is written as it is. Preview with the box empty to see an example.', tone: 'muted' },
  ]
  if (preview) body.push({ type: 'table', caption: `Preview (${preview.length - 1} rows)`, columns: preview[0].slice(0, 20).map(String), rows: preview.slice(1, 21).map((row) => row.slice(0, 20)) })
  if (message) body.push({ type: 'text', text: message.text, tone: message.tone })
  return { body }
}

plugin.onPanel('import', {
  open: async ({ panel }) => panel.show(panelUi('', null)),
  event: async (event, { workbook, panel }) => {
    const text = String(event.values.json ?? '')
    if (event.id !== 'preview' && event.id !== 'insert') return
    let table
    try {
      table = toTable(text.trim() || EXAMPLE)
    } catch (error) {
      return panel.show(panelUi(text, null, { text: error.message, tone: 'error' }))
    }
    if (event.id === 'preview') return panel.show(panelUi(text, table))
    const start = workbook.getActiveCell()
    const target = start.getResizedRange(table.length - 1, table[0].length - 1)
    await target.setValues(table)
    await start.getResizedRange(0, table[0].length - 1).setFormat({ bold: true })
    panel.show(panelUi(text, table, { text: `${table.length - 1} rows × ${table[0].length} columns written to ${await target.getAddress()}.`, tone: 'success' }))
  },
})
