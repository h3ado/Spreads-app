// Data cleaner: a directory example plugin for Spreadsheet App (docs/plugins.md).
// Ribbon buttons that tidy the text cells of the selection (one undo step each), and
// =DATACLEANER.CLEAN(text) for formulas.

/** Trims, collapses runs of spaces, turns non-breaking and other odd spaces into plain ones, drops control characters. */
function tidy(text) {
  return String(text ?? '')
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/g, '')
    .replace(/[  -​  　﻿]/g, ' ')
    .replace(/[ \t]+/g, ' ')
    .replace(/ *\n */g, '\n')
    .trim()
}

function properCase(text) {
  return text.toLowerCase().replace(/(^|[\s\-(["'/])(\p{L})/gu, (_m, before, letter) => before + letter.toUpperCase())
}

function sentenceCase(text) {
  const lower = text.toLowerCase()
  return lower.replace(/(^\s*|[.!?]\s+)(\p{L})/gu, (_m, before, letter) => before + letter.toUpperCase())
}

const ACTIONS = {
  trim: (t) => tidy(t),
  upper: (t) => tidy(t).toUpperCase(),
  lower: (t) => tidy(t).toLowerCase(),
  proper: (t) => properCase(tidy(t)),
  sentence: (t) => sentenceCase(tidy(t)),
}

/** Applies `fn` to the text cells of the selection (formulas, numbers and empty cells are left alone). */
async function cleanSelection(workbook, fn, label) {
  const range = workbook.getSelectedRange()
  const formulas = await range.getFormulas()
  let changed = 0
  const next = formulas.map((row) => row.map((cell) => {
    if (typeof cell !== 'string' || cell === '' || cell.startsWith('=')) return cell
    const cleaned = fn(cell)
    if (cleaned !== cell) changed++
    // Text that now looks like a formula stays text.
    return cleaned.startsWith('=') ? `'${cleaned}` : cleaned
  }))
  if (changed) await range.setValues(next)
  console.log(`${label}: ${changed} cell(s) changed`)
}

plugin.onCommand('trim', ({ workbook }) => cleanSelection(workbook, ACTIONS.trim, 'Trim spaces'))
plugin.onCommand('upper', ({ workbook }) => cleanSelection(workbook, ACTIONS.upper, 'UPPER CASE'))
plugin.onCommand('lower', ({ workbook }) => cleanSelection(workbook, ACTIONS.lower, 'lower case'))
plugin.onCommand('proper', ({ workbook }) => cleanSelection(workbook, ACTIONS.proper, 'Proper Case'))
plugin.onCommand('sentence', ({ workbook }) => cleanSelection(workbook, ACTIONS.sentence, 'Sentence case'))

// =DATACLEANER.CLEAN(A1, ["trim"|"upper"|"lower"|"proper"|"sentence"])
plugin.registerFunction('CLEAN', (text, mode) => {
  const fn = ACTIONS[String(mode ?? 'trim').toLowerCase()]
  if (!fn) throw new Error('Mode must be trim, upper, lower, proper or sentence.')
  return fn(text)
})
