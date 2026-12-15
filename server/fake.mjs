// @ts-check
/**
 * A scripted stand-in for the Claude API, for development without credentials and
 * for tests. It turns a finished message (content blocks, stop reason, usage) into
 * the raw stream events the API sends, and picks a reply from keywords in the last
 * user message. Only the dev server uses it, and only with AI_FAKE=1; the
 * production server never loads it.
 */

/**
 * @typedef {{ type: 'text', text: string }
 *   | { type: 'thinking', thinking: string }
 *   | { type: 'tool_use', id: string, name: string, input: unknown }
 *   | { type: 'fallback', from: { model: string }, to: { model: string } }} ScriptBlock
 * @typedef {{ content: ScriptBlock[], stop_reason: string, stop_details?: unknown, model?: string,
 *   usage?: Record<string, unknown>, chunk?: number }} Script
 */

import { actionReply, systemText } from './fake-actions.mjs'
import { taskReply } from './fake-tasks.mjs'
import { reviewReply } from './fake-review.mjs'
import { varianceReply } from './fake-variance.mjs'

let counter = 0

/** Splits text into stream-sized pieces. @param {string} text @param {number} size */
function pieces(text, size) {
  const out = []
  for (let i = 0; i < text.length; i += size) out.push(text.slice(i, i + size))
  return out.length ? out : ['']
}

/**
 * The raw stream events for a scripted message, in the order the API sends them.
 * @param {Script} script
 * @returns {Array<Record<string, any>>}
 */
export function scriptEvents(script) {
  const chunk = script.chunk ?? 12
  const usage = { input_tokens: 1200, output_tokens: 0, cache_creation_input_tokens: 0, cache_read_input_tokens: 0, ...script.usage }
  /** @type {Array<Record<string, any>>} */
  const events = [{
    type: 'message_start',
    message: {
      id: `msg_fake_${++counter}`, type: 'message', role: 'assistant', model: script.model ?? 'claude-opus-5-5',
      content: [], stop_reason: null, stop_sequence: null, stop_details: null, container: null, context_management: null,
      usage: { ...usage, output_tokens: 1 },
    },
  }]
  script.content.forEach((block, index) => {
    if (block.type === 'text') {
      events.push({ type: 'content_block_start', index, content_block: { type: 'text', text: '', citations: null } })
      for (const text of pieces(block.text, chunk)) events.push({ type: 'content_block_delta', index, delta: { type: 'text_delta', text } })
    } else if (block.type === 'thinking') {
      events.push({ type: 'content_block_start', index, content_block: { type: 'thinking', thinking: '', signature: '' } })
      for (const thinking of pieces(block.thinking, chunk * 2)) events.push({ type: 'content_block_delta', index, delta: { type: 'thinking_delta', thinking } })
      events.push({ type: 'content_block_delta', index, delta: { type: 'signature_delta', signature: 'fake-signature' } })
    } else if (block.type === 'tool_use') {
      events.push({ type: 'content_block_start', index, content_block: { type: 'tool_use', id: block.id, name: block.name, input: {} } })
      const json = typeof block.input === 'string' ? block.input : JSON.stringify(block.input)
      for (const partial_json of pieces(json, chunk * 2)) events.push({ type: 'content_block_delta', index, delta: { type: 'input_json_delta', partial_json } })
    } else if (block.type === 'fallback') {
      events.push({ type: 'content_block_start', index, content_block: block })
    }
    events.push({ type: 'content_block_stop', index })
  })
  const outputTokens = Math.max(1, Math.round(JSON.stringify(script.content).length / 4))
  events.push({
    type: 'message_delta',
    delta: { stop_reason: script.stop_reason, stop_sequence: null, stop_details: script.stop_details ?? null, container: null },
    usage: { ...usage, output_tokens: outputTokens },
  })
  events.push({ type: 'message_stop' })
  return events
}

/** @param {unknown} content @returns {string} */
function textOf(content) {
  if (typeof content === 'string') return content
  if (!Array.isArray(content)) return ''
  return content.map((block) => (block && block.type === 'text' ? block.text : '')).join('\n')
}

/**
 * Picks the scripted reply for a request.
 * @param {{ messages: Array<{ role: string, content: unknown }>, tools?: unknown[], system?: unknown }} params
 * @returns {Script & { delayMs: number }}
 */
export function fakeReply(params) {
  const messages = params.messages
  const last = messages[messages.length - 1]
  const assistantTurns = messages.filter((m) => m.role === 'assistant').length
  const usage = assistantTurns > 0
    ? { input_tokens: 350, cache_read_input_tokens: 2800 + assistantTurns * 400, cache_creation_input_tokens: 400 }
    : { input_tokens: 350, cache_read_input_tokens: 0, cache_creation_input_tokens: 2800 }
  const results = Array.isArray(last.content) ? last.content.filter((b) => b && b.type === 'tool_result') : []
  // The user's latest typed message (not a tool-result message) decides the scenario.
  const lastUser = [...messages].reverse().find((m) => m.role === 'user' && textOf(m.content).trim())
  const prompt = textOf(lastUser?.content).toLowerCase()
  const delayMs = prompt.includes('slow') ? 120 : 25

  // Notebook "Ask Claude to draft" (src/notebook/draft.ts): a short Markdown section with a live value.
  if (!params.tools?.length && systemText(params.system).startsWith('You draft text for one section')) {
    return { content: [{ type: 'text', text: '**Draft.** Sales came in at {{=SUM(C2:C4)}} this quarter.\n\n- East led the regions\n- West was flat' }], stop_reason: 'end_turn', usage, delayMs: 5 }
  }

  if (!params.tools?.length) {
    // =AI() requests: a short single answer, numeric when the prompt asks for a number.
    return { content: [{ type: 'text', text: /number|count|score/.test(prompt) ? '42' : 'positive' }], stop_reason: 'end_turn', usage, delayMs: 5 }
  }

  // Model review ("Explain this number", "Audit this model") has its own scripts.
  const review = reviewReply(/** @type {any} */ (params))
  if (review) return { .../** @type {Script} */ (review), usage, delayMs }

  // "Draft commentary with AI" on a variance block (src/finance/variance) has its own script.
  const variance = varianceReply(/** @type {any} */ (params))
  if (variance) return { .../** @type {Script} */ (variance), usage, delayMs }

  // Task mode (plan, steps, fixes) has its own scripted tasks.
  const task = taskReply(/** @type {any} */ (params))
  if (task) return { .../** @type {Script} */ (task), usage, delayMs }

  // Guided actions (build a model, explain, fix an error, formula from a description) have their own scripts.
  const action = actionReply(/** @type {any} */ (params))
  if (action) return { .../** @type {Script} */ (action), usage, delayMs }

  if (results.length) {
    const rejected = results.some((r) => r.is_error || JSON.stringify(r.content).includes('"rejected"'))
    const lastTool = /** @type {any} */ (messages[messages.length - 2])?.content?.find?.((/** @type {any} */ b) => b.type === 'tool_use')
    if (lastTool?.name === 'read_range' && !rejected && prompt.includes('fill')) {
      return {
        content: [
          { type: 'thinking', thinking: 'Column A holds numbers; doubling them into column C needs three formulas.' },
          { type: 'text', text: 'Column A has numbers. I will put a doubling formula next to each one in column C.' },
          { type: 'tool_use', id: `toolu_fake_${++counter}`, name: 'write_range', input: { range: 'C1:C3', values: [['=A1*2'], ['=A2*2'], ['=A3*2']] } },
          { type: 'tool_use', id: `toolu_fake_${++counter}`, name: 'format_range', input: { range: 'C1:C3', bold: true } },
        ],
        stop_reason: 'tool_use', usage, delayMs,
      }
    }
    return {
      content: [{ type: 'text', text: rejected ? 'Understood: nothing was changed. Tell me what you would like instead.' : 'Done. The changes are in place; the tool results show the recalculated values.' }],
      stop_reason: 'end_turn', usage, delayMs,
    }
  }

  if (prompt.includes('refuse')) {
    return { content: [], stop_reason: 'refusal', stop_details: { type: 'refusal', category: 'cyber', explanation: null }, usage, delayMs }
  }
  if (prompt.includes('fallback')) {
    return {
      model: 'claude-opus-5',
      content: [{ type: 'fallback', from: { model: 'claude-opus-5-5' }, to: { model: 'claude-opus-5' } }, { type: 'text', text: 'This answer came from the fallback model.' }],
      stop_reason: 'end_turn',
      usage: { ...usage, iterations: [{ type: 'message', input_tokens: 10, output_tokens: 0 }, { type: 'fallback_message', input_tokens: 350, output_tokens: 20 }] },
      delayMs,
    }
  }
  // Scenarios for trying the feature-backed tools by hand: they expect data in A1:B4 of the sheet in view.
  if (prompt.includes('chart')) {
    return { content: [{ type: 'tool_use', id: `toolu_fake_${++counter}`, name: 'create_chart', input: { chart_type: 'column', source_range: 'A1:B4', title: 'Scripted chart' } }], stop_reason: 'tool_use', usage, delayMs }
  }
  if (prompt.includes('pivot')) {
    return { content: [{ type: 'tool_use', id: `toolu_fake_${++counter}`, name: 'create_pivot', input: { source_range: 'A1:B4', rows: ['Item'], columns: [], values: [{ column: 'Amount', aggregate: 'sum' }] } }], stop_reason: 'tool_use', usage, delayMs }
  }
  if (prompt.includes('trace')) {
    return {
      content: [
        { type: 'tool_use', id: `toolu_fake_${++counter}`, name: 'trace_precedents', input: { cell: 'B5' } },
        { type: 'tool_use', id: `toolu_fake_${++counter}`, name: 'evaluate_formula', input: { cell: 'B5' } },
        { type: 'tool_use', id: `toolu_fake_${++counter}`, name: 'list_sheets', input: {} },
      ],
      stop_reason: 'tool_use', usage, delayMs,
    }
  }
  if (prompt.includes('fill')) {
    return {
      content: [
        { type: 'thinking', thinking: 'I should look at the data in A1:B3 before writing anything.' },
        { type: 'text', text: 'Let me look at the data first.' },
        { type: 'tool_use', id: `toolu_fake_${++counter}`, name: 'read_range', input: { range: 'A1:B3' } },
      ],
      stop_reason: 'tool_use', usage, delayMs,
    }
  }
  const long = prompt.includes('slow') ? ' This sentence keeps the stream going so the Stop button can be tried.'.repeat(40) : ''
  return {
    content: [
      { type: 'thinking', thinking: 'A short greeting with a list shows the markdown rendering.' },
      { type: 'text', text: `**Hello.** I am a scripted stand-in (AI_FAKE=1), not Claude.\n\n- I can read ranges\n- I can propose changes\n\n\`=SUM(A1:A3)\` adds three cells. See [the docs](https://example.com).${long}` },
    ],
    stop_reason: 'end_turn', usage, delayMs,
  }
}
