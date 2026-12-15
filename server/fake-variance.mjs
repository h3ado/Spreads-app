// @ts-check
/**
 * Scripted replies for "Draft commentary with AI" on a variance block (src/finance/variance,
 * guided action `variance-commentary`), used by the fake API (fake.mjs) with AI_FAKE=1 and by
 * tests. Turn 1: one write_range per line of the <variance_payload> that has no commentary yet,
 * into its commentary cell, with a one-line comment built from the numbers. Turn 2 (after the
 * tool results): one sentence saying whether it was applied.
 */

let counter = 0
const id = () => `toolu_fake_variance_${++counter}`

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

/** The JSON of the <variance_payload> block in a message's text. @param {string} text */
export function variancePayloadOf(text) {
  const match = /<variance_payload[^>]*>\n[^\n]*\n([\s\S]*?)\n<\/variance_payload>/.exec(text)
  if (!match) return null
  try {
    return JSON.parse(match[1])
  } catch {
    return null
  }
}

/** @param {number} n */
const amount = (n) => Math.abs(n).toLocaleString('en-US', { maximumFractionDigits: 1 })

/** @param {any} line */
export function fakeComment(line) {
  const direction = line.variance > 0 ? 'above' : 'below'
  const pct = typeof line.variance_pct === 'number' ? ` (${Math.round(Math.abs(line.variance_pct) * 1000) / 10}%)` : ''
  const verdict = String(line.favourable).includes('▲') ? 'favourable' : String(line.favourable).includes('▼') ? 'unfavourable' : 'no verdict'
  return `${line.line} ${amount(line.variance)}${pct} ${direction} budget, ${verdict}: confirm the driver.`
}

/**
 * @param {{ messages: Array<{ role: string, content: unknown }>, system?: unknown }} params
 * @returns {{ content: any[], stop_reason: string } | null}
 */
export function varianceReply(params) {
  if (!systemText(params.system).includes('Guided action: variance commentary.')) return null
  const turns = params.messages.filter((m) => m.role === 'assistant').length
  if (turns === 0) {
    const first = params.messages.find((m) => m.role === 'user')
    const payload = variancePayloadOf(textOf(first?.content))
    /** @type {any[]} */
    const lines = (payload?.lines ?? []).filter((/** @type {any} */ l) => !String(l.current_commentary ?? '').trim())
    if (!lines.length) return { content: [{ type: 'text', text: 'Every line already has a commentary; nothing to add.' }], stop_reason: 'end_turn' }
    return {
      content: [
        { type: 'text', text: `I propose a one-line comment for the ${lines.length} largest variances.` },
        ...lines.map((l) => ({ type: 'tool_use', id: id(), name: 'write_range', input: { range: l.commentary_cell, values: [[fakeComment(l)]] } })),
      ],
      stop_reason: 'tool_use',
    }
  }
  const last = params.messages[params.messages.length - 1]
  const rejected = JSON.stringify(last?.content ?? '').includes('"rejected"')
  return { content: [{ type: 'text', text: rejected ? 'Understood: no commentary was written.' : 'The commentary is in place; edit any line as you like.' }], stop_reason: 'end_turn' }
}
