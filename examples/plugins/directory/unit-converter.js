// Unit converter: a directory example plugin for Spreadsheet App (docs/plugins.md).
// =UNITCONVERT.CONVERT(value, from, to) and a panel that converts a number or the selected cells.

const UNITS = {
  Length: { m: 1, km: 1000, cm: 0.01, mm: 0.001, mi: 1609.344, yd: 0.9144, ft: 0.3048, in: 0.0254, nmi: 1852 },
  Mass: { kg: 1, g: 0.001, mg: 0.000001, t: 1000, lb: 0.45359237, oz: 0.028349523125, st: 6.35029318 },
  Volume: { l: 1, ml: 0.001, m3: 1000, gal: 3.785411784, qt: 0.946352946, pt: 0.473176473, cup: 0.2365882365, floz: 0.0295735295625, ukgal: 4.54609 },
  Area: { m2: 1, km2: 1e6, ha: 10000, acre: 4046.8564224, ft2: 0.09290304, in2: 0.00064516, mi2: 2589988.110336 },
  Speed: { 'm/s': 1, 'km/h': 1 / 3.6, mph: 0.44704, kn: 1852 / 3600, 'ft/s': 0.3048 },
  Data: { B: 1, KB: 1000, MB: 1e6, GB: 1e9, TB: 1e12, KiB: 1024, MiB: 1048576, GiB: 1073741824 },
  Time: { s: 1, min: 60, h: 3600, day: 86400, week: 604800 },
  Temperature: { C: 'C', F: 'F', K: 'K' },
}

function categoryOf(unit) {
  for (const [category, units] of Object.entries(UNITS)) if (Object.prototype.hasOwnProperty.call(units, unit)) return category
  return null
}

function toCelsius(value, unit) {
  if (unit === 'C') return value
  if (unit === 'F') return (value - 32) * 5 / 9
  return value - 273.15
}

function fromCelsius(value, unit) {
  if (unit === 'C') return value
  if (unit === 'F') return value * 9 / 5 + 32
  return value + 273.15
}

/** Converts, or throws a message saying why not. */
function convert(value, from, to) {
  const number = typeof value === 'number' ? value : Number(String(value).trim())
  if (!Number.isFinite(number)) throw new Error('The value is not a number.')
  const a = categoryOf(from)
  const b = categoryOf(to)
  if (!a) throw new Error(`Unknown unit "${from}".`)
  if (!b) throw new Error(`Unknown unit "${to}".`)
  if (a !== b) throw new Error(`Cannot convert ${a.toLowerCase()} to ${b.toLowerCase()}.`)
  if (a === 'Temperature') return fromCelsius(toCelsius(number, from), to)
  return number * UNITS[a][from] / UNITS[a][to]
}

const round = (n) => Math.round(n * 1e10) / 1e10

// =UNITCONVERT.CONVERT(5, "km", "mi")
plugin.registerFunction('CONVERT', (value, from, to) => round(convert(value, String(from), String(to))))

// =UNITCONVERT.UNITS("Length") lists a category's units (spills down).
plugin.registerFunction('UNITS', (category) => {
  const units = UNITS[String(category ?? '')]
  if (!units) throw new Error('Unknown category.')
  return Object.keys(units).map((u) => [u])
})

function panelUi(state, message) {
  const units = Object.keys(UNITS[state.category])
  const from = units.includes(state.from) ? state.from : units[0]
  const to = units.includes(state.to) ? state.to : units[Math.min(1, units.length - 1)]
  let result = ''
  try {
    result = `${state.value} ${from} = ${round(convert(state.value, from, to))} ${to}`
  } catch (error) {
    result = error.message
  }
  return {
    body: [
      { type: 'select', id: 'category', label: 'Quantity', value: state.category, options: Object.keys(UNITS) },
      { type: 'row', children: [
        { type: 'number', id: 'value', label: 'Value', value: state.value },
        { type: 'select', id: 'from', label: 'From', value: from, options: units },
        { type: 'select', id: 'to', label: 'To', value: to, options: units },
      ] },
      { type: 'text', text: result },
      { type: 'row', children: [
        { type: 'button', id: 'convert', label: 'Convert', variant: 'primary' },
        { type: 'button', id: 'selection', label: 'Convert selected cells' },
      ] },
      { type: 'text', text: 'Converting the selection replaces its numbers (formulas and text are left alone). Undo puts them back.', tone: 'muted' },
      ...(message ? [{ type: 'text', text: message.text, tone: message.tone }] : []),
    ],
  }
}

function stateFrom(values) {
  const category = UNITS[values.category] ? values.category : 'Length'
  const value = typeof values.value === 'number' && Number.isFinite(values.value) ? values.value : 1
  return { category, value, from: String(values.from ?? ''), to: String(values.to ?? '') }
}

async function convertSelection(workbook, state) {
  const units = Object.keys(UNITS[state.category])
  const from = units.includes(state.from) ? state.from : units[0]
  const to = units.includes(state.to) ? state.to : units[1]
  const range = workbook.getSelectedRange()
  const formulas = await range.getFormulas()
  let changed = 0
  const next = formulas.map((row) => row.map((cell) => {
    if (typeof cell === 'number') {
      changed++
      return round(convert(cell, from, to))
    }
    return cell
  }))
  if (changed) await range.setValues(next)
  return { text: `${changed} cell(s) converted from ${from} to ${to}.`, tone: 'success' }
}

plugin.onPanel('converter', {
  open: async ({ panel }) => panel.show(panelUi({ category: 'Length', value: 1, from: 'km', to: 'mi' })),
  event: async (event, { workbook, panel }) => {
    const state = stateFrom(event.values)
    if (event.id === 'category') {
      const units = Object.keys(UNITS[state.category])
      state.from = units[0]
      state.to = units[1]
    }
    const message = event.id === 'selection' ? await convertSelection(workbook, state) : null
    panel.show(panelUi(state, message))
  },
})
