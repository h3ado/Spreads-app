// Text tools: an example plugin for Spreadsheet App (see docs/plugins.md).
// This file is the plugin's source; `node examples/plugins/build.mjs` puts it into
// text-tools.saplugin.json, the file you install from Developer › Plugins….

/** Lower-case words joined by hyphens: "Hello, World!" → "hello-world". */
function slug(text) {
  return String(text ?? '')
    .normalize('NFKD')
    .replace(/\p{M}/gu, '')
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, '-')
    .replace(/^-+|-+$/g, '')
}

function countWords(value) {
  const words = String(value ?? '').trim().match(/\S+/g)
  return words ? words.length : 0
}

function countCharacters(value) {
  return String(value ?? '').length
}

/** "the QUICK brown-fox" → "The Quick Brown-Fox". */
function titleCase(text) {
  return text.toLowerCase().replace(/(^|[\s\-(["'/])(\p{L})/gu, (_match, before, letter) => before + letter.toUpperCase())
}

// =TEXTTOOLS.SLUG(A1)
plugin.registerFunction('SLUG', (text) => slug(text))

// =TEXTTOOLS.WORDCOUNT(A1) or =TEXTTOOLS.WORDCOUNT(A1:B10)
plugin.registerFunction('WORDCOUNT', (value) => {
  if (Array.isArray(value)) return value.flat().reduce((total, cell) => total + countWords(cell), 0)
  return countWords(value)
})

// Ribbon button "Title Case": rewrites the text cells of the selection (formulas are left alone).
// Everything it changes is one undo step.
plugin.onCommand('titleCase', async ({ workbook }) => {
  const range = workbook.getSelectedRange()
  const formulas = await range.getFormulas()
  let changed = 0
  for (let r = 0; r < formulas.length; r++) {
    for (let c = 0; c < formulas[r].length; c++) {
      const value = formulas[r][c]
      if (typeof value !== 'string' || value.startsWith('=')) continue
      const next = titleCase(value)
      if (next !== value) {
        range.getCell(r, c).setValue(next)
        changed++
      }
    }
  }
  console.log(`Title Case: ${changed} cell(s) changed`)
})

// A small panel: words (or characters) in the selected cells.
async function wordCountPanel(workbook, unit) {
  const range = workbook.getSelectedRange()
  const [address, values] = await Promise.all([range.getAddress(), range.getValues()])
  const count = unit === 'characters' ? countCharacters : countWords
  const cells = []
  values.forEach((row) => row.forEach((value) => {
    if (value !== '' && value !== null) cells.push({ text: String(value), n: count(value) })
  }))
  const total = cells.reduce((sum, cell) => sum + cell.n, 0)
  const body = [
    { type: 'heading', text: 'Selection', level: 2 },
    { type: 'text', text: `${address}: ${total} ${unit} in ${cells.length} cell(s)` },
    { type: 'row', children: [
      { type: 'select', id: 'unit', label: 'Count', value: unit, options: [{ value: 'words', label: 'Words' }, { value: 'characters', label: 'Characters' }] },
      { type: 'button', id: 'refresh', label: 'Refresh', variant: 'primary' },
    ] },
  ]
  if (cells.length) {
    const top = cells.slice(0, 20)
    body.push({ type: 'table', caption: `${unit[0].toUpperCase()}${unit.slice(1)} per cell`, columns: ['Text', unit], rows: top.map((cell) => [cell.text.slice(0, 60), cell.n]) })
    if (top.length > 1) body.push({ type: 'chart', chartType: 'column', title: `${unit} per cell`, data: [['Cell', unit], ...top.slice(0, 10).map((cell, i) => [`${i + 1}`, cell.n])] })
  } else {
    body.push({ type: 'text', text: 'Select cells with text, then press Refresh.', tone: 'muted' })
  }
  return { body }
}

plugin.onPanel('wordcount', {
  open: async ({ workbook, panel }) => panel.show(await wordCountPanel(workbook, 'words')),
  event: async (event, { workbook, panel }) => {
    const unit = event.values.unit === 'characters' ? 'characters' : 'words'
    panel.show(await wordCountPanel(workbook, unit))
  },
})
