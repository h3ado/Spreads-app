// @ts-check
/**
 * Scripted replies for the assistant's guided actions (src/ai/actions), used by the
 * fake API (fake.mjs) in development (AI_FAKE=1) and in tests. Each action is
 * recognised from its fixed system text, and each step of its tool-call sequence from
 * how many assistant turns the conversation already has, so a run through the panel
 * exercises the whole loop (proposal, approval, tool results, follow-up) without the
 * real API. Replies are built from the context the app sends (the error context, the
 * sheet context, the summarize_model result), so they fit the workbook in view.
 */

let counter = 0
const id = () => `toolu_fake_act_${++counter}`

/** @param {unknown} content @returns {string} */
function textOf(content) {
  if (typeof content === 'string') return content
  if (!Array.isArray(content)) return ''
  return content.map((block) => (block && block.type === 'text' ? block.text : '')).join('\n')
}

/** @param {unknown} system @returns {string} */
export function systemText(system) {
  if (typeof system === 'string') return system
  if (!Array.isArray(system)) return ''
  return system.map((block) => (block && typeof block.text === 'string' ? block.text : '')).join('\n')
}

/** Which guided action a request belongs to, from its system text. @param {unknown} system */
export function actionOf(system) {
  const text = systemText(system)
  if (text.startsWith('You write one spreadsheet formula')) return 'formula'
  if (text.includes('Guided action: build a model')) return 'build-model'
  if (text.includes('Guided action: explain')) return 'explain'
  if (text.includes('Guided action: fix the error')) return 'fix-error'
  return null
}

/** The JSON inside `<tag>…</tag>` in a message's text. @param {string} text @param {string} tag */
function block(text, tag) {
  const match = new RegExp(`<${tag}>\\s*([\\s\\S]*?)\\s*</${tag}>`).exec(text)
  if (!match) return null
  try {
    return JSON.parse(match[1])
  } catch {
    return null
  }
}

/** @param {Array<{ role: string, content: unknown }>} messages */
function toolResults(messages) {
  const last = messages[messages.length - 1]
  return Array.isArray(last?.content) ? last.content.filter((b) => b && b.type === 'tool_result') : []
}

/** @param {any} result */
const resultText = (result) => (typeof result?.content === 'string' ? result.content : textOf(result?.content))

// ------------------------------------------------------------------ build a model

/** A five-year unit-sales model: an Assumptions sheet of inputs with names, a Forecast sheet of formulas, a summary and a chart. */
export function buildModelCalls() {
  const years = ['Year 1', 'Year 2', 'Year 3', 'Year 4', 'Year 5']
  const cols = ['B', 'C', 'D', 'E', 'F']
  const units = cols.map((c, i) => (i === 0 ? '=UnitsY1' : `=${cols[i - 1]}5*(1+UnitGrowth)`))
  return [
    {
      name: 'build_sheet',
      input: {
        sheet: 'Assumptions',
        sections: [
          { range: 'A1', role: 'title', values: [['Assumptions']] },
          { range: 'A3:A6', role: 'label', values: [['Units sold in year 1'], ['Price per unit ($)'], ['Unit growth per year'], ['Cost per unit ($)']] },
          { range: 'B3', role: 'input', values: [[1000]], number_format: '#,##0' },
          { range: 'B4', role: 'input', values: [[25]], number_format: '$#,##0.00' },
          { range: 'B5', role: 'input', values: [[0.08]], number_format: '0.0%' },
          { range: 'B6', role: 'input', values: [[14]], number_format: '$#,##0.00' },
          { range: 'A8', role: 'note', values: [['Blue cells are inputs: change them and the forecast follows.']] },
        ],
        column_widths: [{ column: 'A', width: 190 }, { column: 'B', width: 90 }],
        names: [
          { name: 'UnitsY1', cell: 'B3', comment: 'Units sold in the first year' },
          { name: 'UnitPrice', cell: 'B4' },
          { name: 'UnitGrowth', cell: 'B5' },
          { name: 'UnitCost', cell: 'B6' },
        ],
      },
    },
    {
      name: 'build_sheet',
      input: {
        sheet: 'Forecast',
        sections: [
          { range: 'A1', role: 'title', values: [['Five-year forecast']] },
          { range: 'A2:B3', role: 'label', values: [['Total profit', null], ['Average margin', null]] },
          { range: 'C2', role: 'output', values: [['=SUM(B8:F8)']], number_format: '$#,##0' },
          { range: 'C3', role: 'output', values: [['=C2/SUM(B6:F6)']], number_format: '0.0%' },
          { range: 'B4:F4', role: 'header', values: [years] },
          { range: 'A5:A8', role: 'label', values: [['Units'], ['Revenue'], ['Costs'], ['Profit']] },
          { range: 'B5:F5', role: 'calculation', values: [units], number_format: '#,##0' },
          { range: 'B6:F6', role: 'calculation', values: [cols.map((c) => `=${c}5*UnitPrice`)], number_format: '#,##0_);(#,##0)' },
          { range: 'B7:F7', role: 'calculation', values: [cols.map((c) => `=${c}5*UnitCost`)], number_format: '#,##0_);(#,##0)' },
          { range: 'B8:F8', role: 'output', values: [cols.map((c) => `=${c}6-${c}7`)], number_format: '#,##0_);(#,##0)' },
        ],
        column_widths: [{ column: 'A', width: 130 }, { column: 'B:F', width: 90 }],
        freeze: { rows: 4, columns: 1 },
        chart: { chart_type: 'line', range: 'A4:F6', title: 'Revenue and units' },
      },
    },
  ]
}

/** @param {Array<{ role: string, content: unknown }>} messages @param {number} turns */
function buildModel(messages, turns) {
  if (turns === 0) {
    return {
      content: [
        { type: 'thinking', thinking: 'A unit-sales model: inputs on their own sheet with names, yearly formulas across columns, a profit summary and a chart.' },
        { type: 'text', text: 'Plan:\n- **Assumptions**: units in year 1, price, unit growth, cost per unit (inputs, named).\n- **Forecast**: units, revenue, costs and profit for five years, all formulas.\n- Outputs: total profit and average margin at the top, and a chart of revenue and units.' },
        ...buildModelCalls().map((call) => ({ type: 'tool_use', id: id(), name: call.name, input: call.input })),
      ],
      stop_reason: 'tool_use',
    }
  }
  const results = toolResults(messages)
  const applied = results.some((r) => resultText(r).includes('"applied"'))
  const check = results.map(resultText).find((t) => t.includes('model_check')) ?? ''
  const issues = /"issues":(\d+)/.exec(check)
  return {
    content: [{
      type: 'text',
      text: applied
        ? `Built **Assumptions** (inputs, named) and **Forecast** (five years of formulas, totals and a chart). The model check found ${issues ? `${issues[1]} issue${issues[1] === '1' ? '' : 's'}` : 'nothing to report'}. Change the blue cells on Assumptions to try other cases.`
        : 'Nothing was built. Tell me what to change in the plan.',
    }],
    stop_reason: 'end_turn',
  }
}

// ------------------------------------------------------------------ explain

/** Numbers as a person would write them (no floating-point tails). @param {unknown} value */
const round = (value) => (typeof value === 'number' && !Number.isInteger(value) ? Number(value.toPrecision(6)) : value)

/** @param {Array<{ role: string, content: unknown }>} messages @param {number} turns */
function explain(messages, turns) {
  if (turns === 0) {
    return {
      content: [
        { type: 'text', text: 'I will start from the model summary.' },
        { type: 'tool_use', id: id(), name: 'summarize_model', input: {} },
      ],
      stop_reason: 'tool_use',
    }
  }
  const summary = toolResults(messages).map(resultText).map((text) => {
    try {
      return JSON.parse(text)
    } catch {
      return null
    }
  }).find((value) => value && value.sheets)
  if (!summary) return { content: [{ type: 'text', text: 'I could not read the model summary.' }], stop_reason: 'end_turn' }
  /** @param {any} b */
  const inputLine = (b) => `- ${b.range}${b.heading ? ` (${b.heading})` : ''}: ${b.cells.map((/** @type {any[]} */ c) => `${c[1] ?? c[0]} = ${round(c[2])}`).join(', ')}`
  /** @param {any} o */
  const outputLine = (o) => `- ${o.cells}${o.label ? ` (${o.label})` : ''}: \`${o.formula}\` = ${round(o.value)}`
  const lines = [
    '**What it is**',
    `A workbook of ${summary.sheets.length} sheet(s): ${summary.sheets.map((/** @type {any} */ s) => `${s.name} (${s.formulas} formulas)`).join(', ')}.`,
    '',
    '**Inputs**',
    ...(summary.inputs.blocks.length ? summary.inputs.blocks.slice(0, 6).map(inputLine) : ['- No typed inputs feed the formulas.']),
    '',
    '**Calculations**',
    ...(summary.flows.length ? summary.flows.map((/** @type {any} */ f) => `- ${f.from} feeds ${f.to} through ${f.references} reference(s), e.g. ${f.example}.`) : ['- Each sheet calculates on its own.']),
    '',
    '**Outputs**',
    ...(summary.outputs.cells.length ? summary.outputs.cells.slice(0, 6).map(outputLine) : ['- No formulas.']),
    '',
    '**Issues**',
    ...(summary.errors.count ? summary.errors.cells.map((/** @type {any[]} */ e) => `- ${e[0]} shows ${e[1]}.`) : ['- None found.']),
  ]
  return { content: [{ type: 'text', text: lines.join('\n') }], stop_reason: 'end_turn' }
}

// ------------------------------------------------------------------ fix an error

/** The bounding range of cell addresses such as "C2". @param {string[]} cells */
function boundingRange(cells) {
  /** @param {string} letters */
  const index = (letters) => [...letters].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0)
  /** @param {number} n */
  const letters = (n) => {
    let out = ''
    for (; n > 0; n = Math.floor((n - 1) / 26)) out = String.fromCharCode(65 + ((n - 1) % 26)) + out
    return out
  }
  const parsed = cells.map((cell) => /^([A-Z]+)(\d+)$/.exec(cell)).filter(Boolean).map((m) => ({ column: index(/** @type {RegExpExecArray} */ (m)[1]), row: Number(/** @type {RegExpExecArray} */ (m)[2]) }))
  if (!parsed.length) return null
  const top = Math.min(...parsed.map((p) => p.row))
  const bottom = Math.max(...parsed.map((p) => p.row))
  const left = Math.min(...parsed.map((p) => p.column))
  const right = Math.max(...parsed.map((p) => p.column))
  return `${letters(left)}${top}:${letters(right)}${bottom}`
}

/** A deterministic fix for the error the context describes. @param {any} context */
export function scriptedFix(context) {
  const formula = String(context.formula ?? '')
  const body = formula.replace(/^=/, '')
  switch (context.error) {
    case '#DIV/0!': {
      const division = /^([A-Z$]+[0-9$]+|[A-Za-z_][A-Za-z0-9_.]*)\/([A-Z$]+[0-9$]+)$/.exec(body)
      if (division) return { formula: `=IF(${division[2]}=0,0,${body})`, explanation: `${division[2]} is 0 or empty, so the division fails; the formula now returns 0 until ${division[2]} has a value.` }
      return { formula: `=IFERROR(${body},0)`, explanation: 'A divisor is zero; the formula now returns 0 in that case.' }
    }
    case '#N/A': {
      const xlookup = /^XLOOKUP\(([^,()]+),([^,()]+),([^,()]+)\)$/i.exec(body)
      if (xlookup) return { formula: `=XLOOKUP(${xlookup[1]},${xlookup[2]},${xlookup[3]},"Not found")`, explanation: `The key in ${xlookup[1]} is not in ${xlookup[2]}; XLOOKUP now shows "Not found" instead of #N/A.` }
      return { formula: `=IFNA(${body},"Not found")`, explanation: 'The lookup key is missing; the formula now says so instead of #N/A.' }
    }
    case '#SPILL!': {
      const blockers = (context.spill?.blockers ?? []).map((/** @type {string} */ b) => b.split('=')[0])
      const clear = boundingRange(blockers)
      return { formula, ...(clear ? { clear } : {}), explanation: clear ? `${clear} is in the way of the ${context.spill.size} result; emptying it lets the formula spill.` : 'The spill area is clear now; re-entering the formula lets it spill.' }
    }
    case '#NAME?': {
      const fixed = formula.replace(/\bSUMM\(/gi, 'SUM(').replace(/\bAVERGE\(/gi, 'AVERAGE(').replace(/\bVLOKUP\(/gi, 'VLOOKUP(')
      return { formula: fixed === formula ? `=IFERROR(${body},"")` : fixed, explanation: fixed === formula ? 'A name is not recognised; the formula now shows blank instead of #NAME?.' : 'A function name was misspelt.' }
    }
    default:
      return { formula: `=IFERROR(${body},"")`, explanation: `The formula returns ${context.error}; it now shows blank instead.` }
  }
}

/** @param {Array<{ role: string, content: unknown }>} messages @param {number} turns */
function fixError(messages, turns) {
  if (turns === 0) {
    const context = block(textOf(messages[0]?.content), 'error_context')
    if (!context) return { content: [{ type: 'text', text: 'There is no error context to work from.' }], stop_reason: 'end_turn' }
    if (!context.formula) return { content: [{ type: 'text', text: `${context.cell} holds ${context.error} as typed text, not a formula: type the value it should have instead.` }], stop_reason: 'end_turn' }
    const fix = scriptedFix(context)
    return {
      content: [
        { type: 'text', text: `Cause: ${(context.likely_cause ?? [])[0] ?? context.error_check ?? context.error}` },
        { type: 'tool_use', id: id(), name: 'fix_formula', input: { cell: context.cell, ...fix } },
      ],
      stop_reason: 'tool_use',
    }
  }
  const applied = toolResults(messages).some((r) => resultText(r).includes('"applied"'))
  return { content: [{ type: 'text', text: applied ? 'Fixed: the cell now calculates without the error.' : 'Left as it was.' }], stop_reason: 'end_turn' }
}

// ------------------------------------------------------------------ formula from a description

/** A formula for a description, from the sheet context: SUMIFS/AVERAGEIFS/COUNTIFS over the matching columns. @param {string} description @param {any} context */
export function scriptedFormula(description, context) {
  const text = description.toLowerCase()
  /** @type {Array<{ column: string, header: string | null, data?: string, type?: string, first_values?: unknown[] }>} */
  const columns = context?.columns ?? []
  const abs = (/** @type {string} */ range) => range.replace(/([A-Z]+)(\d+)/g, '$$$1$$$2')
  const numeric = columns.filter((c) => c.data && c.type === 'number')
  const target = numeric.find((c) => c.header && text.includes(String(c.header).toLowerCase())) ?? numeric[numeric.length - 1]
  const criteria = []
  for (const column of columns) {
    if (!column.data || column.type !== 'string') continue
    const values = [...new Set((column.first_values ?? []).filter((/** @type {unknown} */ v) => typeof v === 'string'))]
    const hit = values.find((value) => new RegExp(`\\b${String(value).toLowerCase().replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}\\b`).test(text))
    if (hit) criteria.push(`${abs(column.data)},"${hit}"`)
  }
  if (!target?.data) return { formula: '=COUNTA(A:A)', explanation: 'No numeric column found, so this counts the filled cells of column A.' }
  const sum = abs(target.data)
  if (/\b(count|how many|number of)\b/.test(text)) {
    return criteria.length ? { formula: `=COUNTIFS(${criteria.join(',')})`, explanation: 'Counts the rows matching the criteria.' } : { formula: `=COUNT(${sum})`, explanation: `Counts the numbers in ${target.header}.` }
  }
  if (/\b(average|mean)\b/.test(text)) {
    return criteria.length ? { formula: `=AVERAGEIFS(${sum},${criteria.join(',')})`, explanation: `Average of ${target.header} for the matching rows.` } : { formula: `=AVERAGE(${sum})`, explanation: `Average of ${target.header}.` }
  }
  return criteria.length ? { formula: `=SUMIFS(${sum},${criteria.join(',')})`, explanation: `Sum of ${target.header} for the matching rows.` } : { formula: `=SUM(${sum})`, explanation: `Sum of ${target.header}.` }
}

/** @param {Array<{ role: string, content: unknown }>} messages @param {number} turns */
function formula(messages, turns) {
  const first = textOf(messages[0]?.content)
  const description = (/^Formula for [^:]+: (.*)$/m.exec(first)?.[1] ?? '').trim()
  const context = block(first, 'sheet_context')
  const refused = toolResults(messages).some((r) => r.is_error)
  const answer = scriptedFormula(description, context)
  // "sumx" in the description scripts a first answer with an unsupported function, to show the repair.
  if (turns === 0 && /sumx/i.test(description)) {
    return { content: [{ type: 'tool_use', id: id(), name: 'propose_formula', input: { formula: answer.formula.replace(/^=SUM(IFS)?\(/, '=SUMX('), explanation: answer.explanation } }], stop_reason: 'tool_use' }
  }
  return {
    content: [{ type: 'tool_use', id: id(), name: 'propose_formula', input: { ...answer, ...(refused ? { explanation: `${answer.explanation} (SUMX is not a function here.)` } : {}) } }],
    stop_reason: 'tool_use',
  }
}

/**
 * The scripted reply for a guided-action request, or null when the request is not one.
 * @param {{ messages: Array<{ role: string, content: unknown }>, system?: unknown }} params
 */
export function actionReply(params) {
  const action = actionOf(params.system)
  if (!action) return null
  const turns = params.messages.filter((m) => m.role === 'assistant').length
  switch (action) {
    case 'build-model': return buildModel(params.messages, turns)
    case 'explain': return explain(params.messages, turns)
    case 'fix-error': return fixError(params.messages, turns)
    case 'formula': return formula(params.messages, turns)
  }
  return null
}
