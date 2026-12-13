// @ts-check
/**
 * Scripted replies for task mode (src/ai/agent), used by the fake API (fake.mjs) with
 * AI_FAKE=1 and by tests. Three whole tasks, picked from the task's description:
 *
 *  - "sales" (mentions a pivot): clean the data with a query, pivot revenue by region
 *    and month, chart the pivot, write a summary sheet. Uses the data in the sheet in
 *    view (headers Region, Month, Revenue), or adds sample data first when it is empty.
 *  - "model" (mentions a check): build a small profit model whose check row shows
 *    FALSE (profit subtracts units, not costs); the self-check flags it and the fix
 *    step corrects the formulas; then a chart.
 *  - "error" (anything else): sample data, then a revenue-per-unit column that divides
 *    by a zero (#DIV/0!); the self-check flags it and the fix step guards the division;
 *    then a chart.
 *
 * The phase comes from the system text ("Task mode: planning|one step|fix"), the step
 * from the <task_step> block, and the turn within it from the number of assistant
 * turns, so a run through the panel exercises the whole flow deterministically.
 */

let counter = 0
const id = () => `toolu_fake_task_${++counter}`

/** @param {unknown} content @returns {string} */
function textOf(content) {
  if (typeof content === 'string') return content
  if (!Array.isArray(content)) return ''
  return content.map((block) => (block && block.type === 'text' ? block.text : '')).join('\n')
}

/** @param {unknown} system @returns {string} */
function systemText(system) {
  if (typeof system === 'string') return system
  if (!Array.isArray(system)) return ''
  return system.map((block) => (block && typeof block.text === 'string' ? block.text : '')).join('\n')
}

/** @param {unknown} system @returns {'plan' | 'step' | 'fix' | null} */
export function taskPhase(system) {
  const text = systemText(system)
  if (text.includes('Task mode: planning.')) return 'plan'
  if (text.includes('Task mode: one step')) return 'step'
  if (text.includes('Task mode: fix')) return 'fix'
  return null
}

/** The text between <tag> and </tag>. @param {string} text @param {string} tag */
function tagged(text, tag) {
  const match = new RegExp(`<${tag}[^>]*>\\s*([\\s\\S]*?)\\s*</${tag}>`).exec(text)
  return match ? match[1] : null
}

/** @param {string | null} text */
function json(text) {
  if (!text) return null
  try {
    return JSON.parse(text)
  } catch {
    return null
  }
}

/** @param {string} description @returns {'sales' | 'model' | 'error'} */
export function taskScenario(description) {
  const text = description.toLowerCase()
  if (text.includes('pivot')) return 'sales'
  if (text.includes('check')) return 'model'
  return 'error'
}

/** @param {any} result */
const resultText = (result) => (typeof result?.content === 'string' ? result.content : textOf(result?.content))

/** @param {Array<{ role: string, content: unknown }>} messages */
function toolResults(messages) {
  const last = messages[messages.length - 1]
  return Array.isArray(last?.content) ? last.content.filter((b) => b && b.type === 'tool_result') : []
}

/** @param {string} name @param {unknown} input */
const call = (name, input) => ({ type: 'tool_use', id: id(), name, input })
/** @param {string} text */
const say = (text) => ({ type: 'text', text })
const done = (/** @type {any[]} */ ...content) => ({ content, stop_reason: 'end_turn' })
const calls = (/** @type {any[]} */ ...content) => ({ content, stop_reason: 'tool_use' })

const quote = (/** @type {string} */ name) => (/^[A-Za-z_][A-Za-z0-9_]*$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`)

// ------------------------------------------------------------------ sample data

const SAMPLE_SALES = [
  ['Region', 'Month', 'Revenue'],
  [' east', 'Jan', 1200], ['West ', 'Jan', 950], ['north', 'Jan', 700],
  ['EAST', 'Feb', 1350], ['west', 'Feb', 1010], ['North', 'Feb', 760],
  ['East', 'Mar', 1500], ['West', 'Mar', 1100], ['north ', 'Mar', 820],
  ['West', 'Mar', 1100],
]

/** The sample sales sheet as a build: text in label sections, numbers as inputs. */
function sampleSalesBuild() {
  const n = SAMPLE_SALES.length
  return {
    sheet: 'Sales data',
    sections: [
      { range: 'A1:C1', role: 'header', values: [SAMPLE_SALES[0]] },
      { range: `A2:B${n}`, role: 'label', values: SAMPLE_SALES.slice(1).map((row) => [row[0], row[1]]) },
      { range: `C2:C${n}`, role: 'input', values: SAMPLE_SALES.slice(1).map((row) => [row[2]]), number_format: '#,##0' },
    ],
    column_widths: [{ column: 'A:C', width: 100 }],
  }
}

// ------------------------------------------------------------------ planning

/** @param {any[]} messages @param {number} turns @param {'sales' | 'model' | 'error'} scenario */
function plan(messages, turns, scenario) {
  const first = textOf(messages[0]?.content)
  const context = json(tagged(first, 'workbook_context')) ?? {}
  if (turns === 0) {
    const reads = [call('list_sheets', {})]
    if (scenario === 'sales' && context.active_sheet_used_range) {
      const header = String(context.active_sheet_used_range).replace(/^([A-Z]+)\d+:([A-Z]+)\d+$/, '$11:$21')
      reads.push(call('read_range', { range: `${quote(context.active_sheet)}!${header}` }))
    }
    return calls(say('I will look at the workbook first.'), ...reads)
  }
  const results = toolResults(messages)
  if (results.some((r) => r.is_error && resultText(r).includes('invalid_plan'))) {
    return done(say('That plan does not fit the task\'s budget, so I have not proposed one. Raise the step limit or describe a smaller task.'))
  }
  if (turns > 1) return done(say('The plan is ready for your review.'))

  if (scenario === 'sales') {
    // The data in view (its headers read in turn 0), or sample data on a new sheet.
    const header = results.map(resultText).map(json).find((r) => r && Array.isArray(r.cells))
    /** @type {Record<string, string>} */
    const columns = {}
    let source = `'Sales data'!A1:C${SAMPLE_SALES.length}`
    const steps = []
    if (header && context.active_sheet_used_range) {
      for (const cell of header.cells) {
        const name = String(cell[1] ?? '').trim()
        if (/^region$/i.test(name)) columns.region = name
        if (/^month$/i.test(name)) columns.month = name
        if (/^revenue$/i.test(name)) columns.revenue = name
      }
      source = `${quote(context.active_sheet)}!${context.active_sheet_used_range}`
    }
    if (!columns.region || !columns.month || !columns.revenue) {
      Object.assign(columns, { region: 'Region', month: 'Month', revenue: 'Revenue' })
      source = `'Sales data'!A1:C${SAMPLE_SALES.length}`
      steps.push({ title: 'Add sample sales data', tools: ['build_sheet'], expected_result: 'A "Sales data" sheet with Region, Month and Revenue columns.', details: 'No sales data was found in view, so the task starts from a small sample.' })
    }
    const details = JSON.stringify({ source, ...columns })
    steps.push(
      { title: 'Clean the data with a query', tools: ['create_query', 'load_query'], expected_result: 'A "Clean data" sheet: regions trimmed and capitalised, revenue as numbers, duplicate rows removed.', details },
      { title: 'Pivot revenue by region and month', tools: ['create_pivot'], expected_result: 'A pivot table with regions down the side, months across and the sum of revenue.', details },
      { title: 'Chart the pivot', tools: ['create_chart'], expected_result: 'A column chart of revenue by region and month.', details },
      { title: 'Write a one-paragraph summary sheet', tools: ['build_sheet'], expected_result: 'A "Summary" sheet with total revenue (a formula) and a short paragraph.', details },
    )
    return calls(
      say(`Plan: ${steps.length} steps, from cleaning to a summary.`),
      call('propose_plan', { summary: 'Clean the sales data, pivot revenue by region and month, chart it and summarise it on its own sheet.', steps }),
    )
  }
  if (scenario === 'model') {
    return calls(
      say('Plan: build the model with a check row, then chart it.'),
      call('propose_plan', {
        summary: 'Build a three-year profit model with a check row, then chart it.',
        steps: [
          { title: 'Build the profit model', tools: ['build_sheet'], expected_result: 'A "Model" sheet: inputs, three years of units, revenue, costs and profit, and a check row that shows TRUE.' },
          { title: 'Chart the model by year', tools: ['create_chart'], expected_result: 'A line chart of the model rows by year.' },
        ],
      }),
    )
  }
  return calls(
    say('Plan: sample data, a revenue-per-unit column, then a chart.'),
    call('propose_plan', {
      summary: 'Add the sample data, work out revenue per unit, and chart revenue by item.',
      steps: [
        { title: 'Add the sample data', tools: ['build_sheet'], expected_result: 'A "Units" sheet with items, revenue and units sold.' },
        { title: 'Add revenue per unit', tools: ['write_range'], expected_result: 'Column D of "Units": revenue divided by units for each item.' },
        { title: 'Chart revenue by item', tools: ['create_chart'], expected_result: 'A column chart of revenue by item.' },
      ],
    }),
  )
}

// ------------------------------------------------------------------ steps

/** The used range of a sheet in a list_sheets result. @param {any[]} results @param {(sheet: any) => boolean} pick */
function sheetFrom(results, pick) {
  for (const result of results) {
    const parsed = json(resultText(result))
    const sheet = parsed?.sheets?.find(pick)
    if (sheet) return sheet
  }
  return null
}

/** The closing lines of a step from its tool results. @param {any[]} results @param {string} what */
function closing(results, what) {
  const texts = results.map(resultText)
  if (texts.some((t) => t.includes('"applied"'))) return done(say(`Done: ${what}`))
  if (texts.some((t) => t.includes('"rejected"'))) return done(say('Left unchanged: the change was rejected. I would keep the same approach unless you say what to change.'))
  return done(say(`Could not finish: ${texts.find((t) => t) ?? 'no result'}`))
}

/** @param {string} title @param {any} details @param {number} turns @param {any[]} results */
function salesStep(title, details, turns, results) {
  const d = details ?? {}
  if (/sample/i.test(title)) {
    if (turns === 0) return calls(say('Adding a small sample of sales data.'), call('build_sheet', sampleSalesBuild()))
    return closing(results, 'the "Sales data" sheet holds the sample.')
  }
  if (/clean/i.test(title)) {
    if (turns === 0) {
      return calls(
        say('One query cleans the data and loads it onto a new sheet.'),
        call('create_query', {
          name: 'Clean sales',
          source_range: d.source,
          steps: [
            { type: 'transform', columns: [d.region], op: 'trim' },
            { type: 'transform', columns: [d.region], op: 'proper' },
            { type: 'changeType', changes: [{ column: d.revenue, to: 'number' }] },
            { type: 'removeDuplicates', columns: [] },
          ],
        }),
        call('load_query', { query: 'Clean sales', destination: 'new_sheet', sheet_name: 'Clean data' }),
      )
    }
    return closing(results, 'the query "Clean sales" loaded the cleaned rows into "Clean data".')
  }
  if (/pivot/i.test(title)) {
    if (turns === 0) return calls(say('Checking the size of the clean data.'), call('list_sheets', {}))
    if (turns === 1) {
      const sheet = sheetFrom(results, (s) => s.name === 'Clean data')
      const range = sheet?.used_range ?? 'A1:C10'
      return calls(call('create_pivot', { source_range: `'Clean data'!${range}`, rows: [d.region], columns: [d.month], values: [{ column: d.revenue, aggregate: 'sum' }] }))
    }
    return closing(results, 'the pivot of revenue by region and month is on its own sheet.')
  }
  if (/chart/i.test(title)) {
    if (turns === 0) return calls(say('Finding the pivot.'), call('list_sheets', {}))
    if (turns === 1) {
      const sheet = sheetFrom(results, (s) => (s.pivots ?? []).length > 0)
      if (!sheet?.used_range) return done(say('I could not find the pivot table to chart.'))
      return calls(call('create_chart', { chart_type: 'column', source_range: `${quote(sheet.name)}!${sheet.used_range}`, title: 'Revenue by region and month' }))
    }
    return closing(results, 'the column chart sits next to the pivot.')
  }
  if (turns === 0) {
    return calls(call('build_sheet', {
      sheet: 'Summary',
      sections: [
        { range: 'A1', role: 'title', values: [['Sales summary']] },
        { range: 'A3', role: 'label', values: [['Total revenue']] },
        { range: 'B3', role: 'output', values: [["=SUM('Clean data'!C:C)"]], number_format: '#,##0' },
        { range: 'A5', role: 'note', values: [['Revenue was cleaned with the query "Clean sales" (regions trimmed and capitalised, duplicates removed), pivoted by region and month, and charted. East leads in every month and all regions grew from January to March.']] },
      ],
      column_widths: [{ column: 'A', width: 160 }],
    }))
  }
  return closing(results, 'the "Summary" sheet has the total and a short paragraph.')
}

const MODEL_COLUMNS = ['B', 'C', 'D']

/** @param {string} title @param {'step' | 'fix'} kind @param {number} turns @param {any[]} results */
function modelStep(title, kind, turns, results) {
  if (kind === 'fix') {
    if (turns === 0) return calls(say('Correcting the profit row.'), call('write_range', { range: 'Model!B11:D11', values: [MODEL_COLUMNS.map((c) => `=${c}9-${c}10`)] }))
    return closing(results, 'profit is now revenue minus costs in Model!B11:D11.')
  }
  if (/build/i.test(title)) {
    if (turns === 0) {
      return calls(say('Building the model in one sheet.'), call('build_sheet', {
        sheet: 'Model',
        sections: [
          { range: 'A1', role: 'title', values: [['Profit model']] },
          { range: 'A3:A5', role: 'label', values: [['Units in year 1'], ['Price per unit'], ['Cost per unit']] },
          { range: 'B3:B5', role: 'input', values: [[1200], [30], [18]], number_format: '#,##0' },
          { range: 'B7:D7', role: 'header', values: [['Year 1', 'Year 2', 'Year 3']] },
          { range: 'A8:A12', role: 'label', values: [['Units'], ['Revenue'], ['Costs'], ['Profit'], ['Check: profit = revenue - costs']] },
          { range: 'B8:D8', role: 'calculation', values: [['=B3', '=B8*1.1', '=C8*1.1']], number_format: '#,##0' },
          { range: 'B9:D9', role: 'calculation', values: [MODEL_COLUMNS.map((c) => `=${c}8*$B$4`)], number_format: '#,##0' },
          { range: 'B10:D10', role: 'calculation', values: [MODEL_COLUMNS.map((c) => `=${c}8*$B$5`)], number_format: '#,##0' },
          // The scripted mistake: units are subtracted instead of costs.
          { range: 'B11:D11', role: 'output', values: [MODEL_COLUMNS.map((c) => `=${c}9-${c}8`)], number_format: '#,##0' },
          { range: 'B12:D12', role: 'calculation', values: [MODEL_COLUMNS.map((c) => `=ROUND(${c}11-(${c}9-${c}10),6)=0`)] },
        ],
        column_widths: [{ column: 'A', width: 210 }],
      }))
    }
    return closing(results, 'the "Model" sheet has inputs, three years and a check row.')
  }
  if (turns === 0) return calls(call('create_chart', { chart_type: 'line', source_range: 'Model!A7:D11', title: 'Profit model by year' }))
  return closing(results, 'the line chart shows the model by year.')
}

/** @param {string} title @param {'step' | 'fix'} kind @param {number} turns @param {any[]} results */
function errorStep(title, kind, turns, results) {
  if (kind === 'fix') {
    if (turns === 0) return calls(say('Guarding the division.'), call('write_range', { range: 'Units!D2:D5', values: [2, 3, 4, 5].map((r) => [`=IF(C${r}=0,0,B${r}/C${r})`]) }))
    return closing(results, 'revenue per unit shows 0 for items with no units.')
  }
  if (/sample/i.test(title)) {
    if (turns === 0) {
      return calls(call('build_sheet', {
        sheet: 'Units',
        sections: [
          { range: 'A1:C1', role: 'header', values: [['Item', 'Revenue', 'Units']] },
          { range: 'A2:A5', role: 'label', values: [['Widgets'], ['Gadgets'], ['Gizmos'], ['Doohickeys']] },
          { range: 'B2:C5', role: 'input', values: [[1200, 40], [900, 30], [0, 0], [450, 15]], number_format: '#,##0' },
        ],
        column_widths: [{ column: 'A:D', width: 110 }],
      }))
    }
    return closing(results, 'the "Units" sheet holds four items.')
  }
  if (/per unit/i.test(title)) {
    if (turns === 0) return calls(call('write_range', { range: 'Units!D1:D5', values: [['Revenue per unit'], ...[2, 3, 4, 5].map((r) => [`=B${r}/C${r}`])] }))
    return closing(results, 'column D divides revenue by units.')
  }
  if (turns === 0) return calls(call('create_chart', { chart_type: 'column', source_range: 'Units!A1:B5', title: 'Revenue by item' }))
  return closing(results, 'the column chart shows revenue by item.')
}

/** @param {any[]} messages @param {number} turns @param {'sales' | 'model' | 'error'} scenario */
function step(messages, turns, scenario) {
  const first = textOf(messages[0]?.content)
  const info = json(tagged(first, 'task_step')) ?? {}
  const results = toolResults(messages)
  const title = String(info.title ?? '')
  const kind = info.kind === 'fix' ? 'fix' : 'step'
  if (scenario === 'sales') return salesStep(title, json(info.details ?? null), turns, results)
  if (scenario === 'model') return modelStep(title, kind, turns, results)
  return errorStep(title, kind, turns, results)
}

// ------------------------------------------------------------------ fix proposals

/** @param {any[]} messages @param {number} turns @param {'sales' | 'model' | 'error'} scenario */
function fix(messages, turns, scenario) {
  const first = textOf(messages[0]?.content)
  const check = json(tagged(first, 'self_check')) ?? {}
  if (turns === 0) {
    const cell = (check.failing_check_cells?.[0]?.[0] ?? check.new_error_cells?.[0]?.[0] ?? '').split('!')[0]
    return calls(say('Reading the cells the self-check flagged.'), call('read_range', { range: `${cell || 'A1'}!A1:E12` }))
  }
  if (turns > 1) return done(say('The fix step is in the plan.'))
  if (scenario === 'model') {
    return calls(
      say('Profit subtracts units instead of costs (=B9-B8), so the check row shows FALSE.'),
      call('propose_fix_step', {
        explanation: 'Profit in Model!B11:D11 subtracts units (row 8) instead of costs (row 10), so the check row shows FALSE.',
        title: 'Correct the profit formulas',
        tools: ['write_range'],
        expected_result: 'Model!B12:D12 show TRUE.',
        details: 'Model!B11:D11 become =B9-B10, =C9-C10, =D9-D10.',
      }),
    )
  }
  const errors = (check.new_error_cells ?? []).map((/** @type {any[]} */ e) => e[0]).join(', ')
  return calls(
    say(`Gizmos sold 0 units, so ${errors || 'the new column'} divides by zero (#DIV/0!).`),
    call('propose_fix_step', {
      explanation: `Gizmos has 0 units, so the revenue-per-unit formula divides by zero in ${errors || 'column D'}.`,
      title: 'Guard revenue per unit against zero units',
      tools: ['write_range'],
      expected_result: 'No error cells in Units!D2:D5.',
      details: 'Units!D2:D5 become =IF(C2=0,0,B2/C2) and so on.',
    }),
  )
}

/**
 * The scripted reply for a task-mode request, or null when the request is not one.
 * @param {{ messages: Array<{ role: string, content: unknown }>, system?: unknown }} params
 */
export function taskReply(params) {
  const phase = taskPhase(params.system)
  if (!phase) return null
  const first = textOf(params.messages[0]?.content)
  const scenario = taskScenario(tagged(first, 'task') ?? first)
  const turns = params.messages.filter((m) => m.role === 'assistant').length
  if (phase === 'plan') return plan(params.messages, turns, scenario)
  if (phase === 'fix') return fix(params.messages, turns, scenario)
  return step(params.messages, turns, scenario)
}
