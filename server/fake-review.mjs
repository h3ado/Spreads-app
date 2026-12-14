// @ts-check
/**
 * Scripted replies for model review (src/ai/review, src/ai/agent/audit.ts), used by the
 * fake API (fake.mjs) with AI_FAKE=1 and by tests:
 *
 *  - "Explain this number": one plain-English answer built from the <explain_payload>
 *    the app sent, citing the explained cell and its precedents exactly as the payload
 *    writes them (so the panel links them), plus one reference the payload does not
 *    hold (Sheet1!Z999, which must stay plain text).
 *  - "Audit this model": turn 1 calls the five audit checks; turn 2 summarises the top
 *    findings and proposes ONE fix (fix_formula with the pattern formula of the first
 *    typed number among formulas, if any); turn 3 calls report_audit with three findings.
 *
 * The phase is recognised from the fixed system text, the turn from the number of
 * assistant turns, so a run through the panel is deterministic.
 */

let counter = 0
const id = () => `toolu_fake_review_${++counter}`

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

/** @param {unknown} system @returns {'explain-number' | 'audit' | null} */
export function reviewPhase(system) {
  const text = systemText(system)
  if (text.includes('Guided action: walk through one number.')) return 'explain-number'
  if (text.includes('Model audit mode.')) return 'audit'
  return null
}

/** The JSON of the <explain_payload> block in a message's text. @param {string} text */
export function explainPayloadOf(text) {
  const match = /<explain_payload[^>]*>\n[^\n]*\n([\s\S]*?)\n<\/explain_payload>/.exec(text)
  if (!match) return null
  try {
    return JSON.parse(match[1])
  } catch {
    return null
  }
}

/** @param {any} value */
const show = (value) => (value === null || value === undefined ? 'empty' : String(value))

/** @param {Array<{ role: string, content: unknown }>} messages */
function explain(messages) {
  const first = messages.find((m) => m.role === 'user')
  const payload = explainPayloadOf(textOf(first?.content))
  if (!payload) return { content: [{ type: 'text', text: 'I could not read the cell details the app sent.' }], stop_reason: 'end_turn' }
  /** @type {any[]} */
  const cells = payload.cells ?? []
  const root = cells[0]
  const lines = [`**${root.ref}** shows ${show(root.shown ?? root.value)}${root.label ? ` (${root.label})` : ''}.`, '']
  if (root.formula) {
    lines.push('How it is worked out:', '')
    for (const cell of cells.slice(1, 7)) {
      const what = cell.formula ? `is calculated from ${(cell.reads ?? []).slice(0, 3).join(', ') || 'other cells'}` : 'is a typed input'
      lines.push(`- ${cell.ref}${cell.label ? ` (${cell.label})` : ''} ${what}: ${show(cell.shown ?? cell.value)}.`)
    }
    for (const range of (payload.ranges ?? []).slice(0, 2)) lines.push(`- ${range.ref} holds ${range.cells} cells${range.label ? ` (${range.label})` : ''}.`)
    const inputs = cells.filter((c) => c.level > 0 && !c.formula).map((c) => c.ref)
    lines.push('', inputs.length ? `It ultimately depends on the inputs ${inputs.slice(0, 5).join(', ')}.` : 'It depends on no typed inputs.')
  } else {
    lines.push('It is a typed number, not a formula, so nothing feeds it.')
  }
  lines.push('', 'Sheet1!Z999 is not part of this calculation.')
  return { content: [{ type: 'text', text: lines.join('\n') }], stop_reason: 'end_turn' }
}

/** @param {any} result */
const resultText = (result) => (typeof result?.content === 'string' ? result.content : textOf(result?.content))

/** @param {string} text */
function parse(text) {
  try {
    return JSON.parse(text)
  } catch {
    return null
  }
}

const SEVERITY = { high: 0, medium: 1, low: 2 }

/** Every finding the audit checks returned, most severe first. @param {Array<{ role: string, content: unknown }>} messages */
function auditFindings(messages) {
  /** @type {any[]} */
  const all = []
  for (const message of messages) {
    if (message.role !== 'user' || !Array.isArray(message.content)) continue
    for (const block of message.content) {
      if (!block || block.type !== 'tool_result') continue
      const result = parse(resultText(block))
      if (result && Array.isArray(result.findings) && typeof result.source === 'string') {
        for (const finding of result.findings) all.push({ ...finding, source: result.source })
      }
    }
  }
  return all.sort((a, b) => (SEVERITY[/** @type {'high'} */ (a.severity)] ?? 3) - (SEVERITY[/** @type {'high'} */ (b.severity)] ?? 3))
}

/** Three findings for the report: the one with a fix first, then one per rule, most severe first. @param {any[]} findings */
function topThree(findings) {
  /** @type {any[]} */
  const out = []
  const rules = new Set()
  const fixable = findings.find((f) => f.pattern_formula)
  for (const finding of fixable ? [fixable, ...findings] : findings) {
    if (rules.has(finding.rule)) continue
    rules.add(finding.rule)
    out.push(finding)
    if (out.length === 3) break
  }
  // Fewer than three rules: fill up with other cells.
  for (const finding of findings) {
    if (out.length === 3) break
    if (!out.some((f) => f.cell === finding.cell)) out.push(finding)
  }
  return out
}

/** @param {Array<{ role: string, content: unknown }>} messages @param {number} turns */
function audit(messages, turns) {
  if (turns === 0) {
    return {
      content: [
        { type: 'text', text: 'I will run the audit checks over the whole workbook first.' },
        ...['audit_model_check', 'audit_error_checks', 'audit_lint', 'audit_tests', 'audit_inputs'].map((name) => ({ type: 'tool_use', id: id(), name, input: {} })),
      ],
      stop_reason: 'tool_use',
    }
  }
  const findings = auditFindings(messages)
  const top = topThree(findings)
  const candidate = top.find((f) => f.pattern_formula)
  const fixTurn = turns === 1 && candidate
  if (fixTurn) {
    const lines = [
      `The checks found ${findings.length} item${findings.length === 1 ? '' : 's'}. The top issues:`,
      '',
      ...top.map((f) => `- ${f.cell}: ${f.reason}`),
      '',
      `I propose a fix for ${candidate.cell} first: it should follow its row's formula.`,
    ]
    return {
      content: [
        { type: 'text', text: lines.join('\n') },
        { type: 'tool_use', id: id(), name: 'fix_formula', input: { cell: candidate.cell, formula: candidate.pattern_formula, explanation: 'A typed number breaks the row of formulas; the pattern formula keeps it up to date.' } },
      ],
      stop_reason: 'tool_use',
    }
  }
  // The fix's result (if one was proposed) decides what the report says about it.
  const last = messages[messages.length - 1]
  const fixResult = Array.isArray(last?.content) ? last.content.find((b) => b && b.type === 'tool_result') : null
  const applied = fixResult && resultText(fixResult).includes('"applied"')
  const report = top.map((f) => ({
    severity: f.severity,
    title: f.rule === 'hardcodedInput' ? 'Typed number in a row of formulas' : f.rule === 'unusedInput' ? 'Input no formula reads' : f.rule === 'hardCoded' ? 'Hard-coded number in a formula' : `Check: ${f.rule}`,
    cells: [f.cell],
    explanation: f.reason,
    ...(candidate && f.cell === candidate.cell ? { fix: applied ? `Replaced with ${candidate.pattern_formula} (applied).` : `Proposed ${candidate.pattern_formula}; not applied.` } : {}),
  }))
  return {
    content: [
      { type: 'text', text: candidate ? (applied ? `The fix for ${candidate.cell} is applied. Here is the report.` : `The fix for ${candidate.cell} was not applied. Here is the report.`) : 'Here is the report.' },
      { type: 'tool_use', id: id(), name: 'report_audit', input: { summary: `The model works, but ${top.length} issue${top.length === 1 ? ' needs' : 's need'} attention; the most important is ${top[0]?.cell ?? 'none'}.`, findings: report } },
    ],
    stop_reason: 'tool_use',
  }
}

/**
 * The scripted reply for a model-review request, or null for other requests.
 * @param {{ messages: Array<{ role: string, content: unknown }>, system?: unknown }} params
 */
export function reviewReply(params) {
  const phase = reviewPhase(params.system)
  if (!phase) return null
  const turns = params.messages.filter((m) => m.role === 'assistant').length
  return phase === 'explain-number' ? explain(params.messages) : audit(params.messages, turns)
}
