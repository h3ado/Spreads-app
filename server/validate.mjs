// @ts-check
/**
 * Checks a Messages request body sent by the browser before the server forwards it.
 *
 * The browser is not trusted with the model choice or with any field the app does
 * not use: only the fields below pass, the model is pinned here, and the beta
 * fallbacks are added here. Anything else is refused with a 400, so a page that
 * somehow reaches the endpoint cannot turn it into a general-purpose API key.
 */

export const DEFAULT_MODEL = 'claude-opus-5-5'
/** Server-side fallbacks on a refusal (shared/model-migration.md, refusal section): the "default" form needs this beta. */
export const FALLBACK_BETA = 'server-side-fallback-2026-07-01'
export const MAX_BODY_BYTES = 4 * 1024 * 1024
export const MAX_OUTPUT_TOKENS = 64000
const MAX_MESSAGES = 600
const MAX_TOOLS = 40
const EFFORTS = new Set(['low', 'medium', 'high'])
const DISPLAYS = new Set(['summarized', 'omitted'])
const ALLOWED = new Set(['model', 'max_tokens', 'messages', 'system', 'tools', 'thinking', 'output_config'])
const TOOL_KEYS = new Set(['name', 'description', 'input_schema', 'strict', 'eager_input_streaming', 'cache_control'])

/**
 * @typedef {{ ok: true, params: Record<string, unknown> } | { ok: false, status: number, message: string }} Validation
 */

/** @param {string} message @returns {Validation} */
const fail = (message) => ({ ok: false, status: 400, message })

/** @param {unknown} value @returns {value is Record<string, unknown>} */
const isObject = (value) => typeof value === 'object' && value !== null && !Array.isArray(value)

/** @param {unknown} cache @returns {boolean} */
const validCache = (cache) => cache === undefined || (isObject(cache) && cache.type === 'ephemeral' && Object.keys(cache).length === 1)

/**
 * @param {unknown} body parsed JSON
 * @param {{ model?: string }} [options] `model` overrides the pinned model (server configuration only)
 * @returns {Validation}
 */
export function validateMessagesRequest(body, options = {}) {
  const model = options.model || DEFAULT_MODEL
  if (!isObject(body)) return fail('The request body must be a JSON object.')
  for (const key of Object.keys(body)) if (!ALLOWED.has(key)) return fail(`Field "${key}" is not accepted.`)
  if (body.model !== undefined && body.model !== model) return fail('The model is chosen by the server.')

  const maxTokens = body.max_tokens
  if (typeof maxTokens !== 'number' || !Number.isInteger(maxTokens) || maxTokens < 1 || maxTokens > MAX_OUTPUT_TOKENS) {
    return fail(`max_tokens must be an integer from 1 to ${MAX_OUTPUT_TOKENS}.`)
  }

  const messages = body.messages
  if (!Array.isArray(messages) || messages.length === 0 || messages.length > MAX_MESSAGES) return fail('messages must be a non-empty array.')
  for (const message of messages) {
    if (!isObject(message) || (message.role !== 'user' && message.role !== 'assistant')) return fail('Each message needs the role user or assistant.')
    if (typeof message.content !== 'string' && !Array.isArray(message.content)) return fail('Each message needs content.')
  }
  if (/** @type {Record<string, unknown>} */ (messages[0]).role !== 'user') return fail('The first message must be from the user.')

  if (body.system !== undefined) {
    const system = body.system
    const blocks = typeof system === 'string' ? [] : system
    if (!Array.isArray(blocks)) return fail('system must be text or a list of text blocks.')
    for (const block of blocks) {
      if (!isObject(block) || block.type !== 'text' || typeof block.text !== 'string' || !validCache(block.cache_control)) return fail('system blocks must be text.')
    }
  }

  if (body.tools !== undefined) {
    if (!Array.isArray(body.tools) || body.tools.length > MAX_TOOLS) return fail(`tools must be a list of at most ${MAX_TOOLS}.`)
    for (const tool of body.tools) {
      if (!isObject(tool) || typeof tool.name !== 'string' || !isObject(tool.input_schema)) return fail('Each tool needs a name and an input_schema.')
      // Client tools only: a server tool (web fetch, code execution...) has a `type` and is refused here.
      for (const key of Object.keys(tool)) if (!TOOL_KEYS.has(key)) return fail(`Tool field "${key}" is not accepted.`)
      if (!validCache(tool.cache_control)) return fail('Invalid cache_control on a tool.')
    }
  }

  if (body.thinking !== undefined) {
    const thinking = body.thinking
    if (!isObject(thinking) || thinking.type !== 'adaptive') return fail('thinking must be {type: "adaptive"}.')
    for (const key of Object.keys(thinking)) if (key !== 'type' && key !== 'display') return fail(`thinking.${key} is not accepted.`)
    if (thinking.display !== undefined && !DISPLAYS.has(/** @type {string} */ (thinking.display))) return fail('thinking.display must be summarized or omitted.')
  }

  if (body.output_config !== undefined) {
    const config = body.output_config
    if (!isObject(config) || Object.keys(config).some((key) => key !== 'effort') || !EFFORTS.has(/** @type {string} */ (config.effort))) {
      return fail('output_config may only set effort to low, medium or high.')
    }
  }

  const params = {
    ...body,
    model,
    betas: [FALLBACK_BETA],
    // Re-runs a refused request on the model Anthropic recommends for that refusal category.
    fallbacks: 'default',
  }
  return { ok: true, params }
}

/**
 * Whether a request comes from the app's own page. Blocks other websites (Origin) and
 * DNS rebinding (Host) from spending the user's credits through this server.
 *
 * @param {{ method?: string, host?: string, origin?: string, secFetchSite?: string }} request
 * @param {{ port: number, extraHosts?: string[] }} server
 */
export function checkOrigin(request, server) {
  const hosts = new Set(['localhost', '127.0.0.1', '[::1]', ...(server.extraHosts ?? [])].map((name) => `${name}:${server.port}`))
  if (!request.host || !hosts.has(request.host.toLowerCase())) return { ok: false, message: 'Unknown host.' }
  if (request.secFetchSite && request.secFetchSite !== 'same-origin' && request.secFetchSite !== 'none') return { ok: false, message: 'Cross-site request refused.' }
  if (request.origin === undefined) {
    // Browsers always send Origin on POST; a missing one on a POST is not the app.
    return request.method === 'GET' ? { ok: true } : { ok: false, message: 'Origin required.' }
  }
  let origin
  try {
    origin = new URL(request.origin)
  } catch {
    return { ok: false, message: 'Bad origin.' }
  }
  if (origin.protocol !== 'http:' && origin.protocol !== 'https:') return { ok: false, message: 'Bad origin.' }
  if (!hosts.has(origin.host.toLowerCase())) return { ok: false, message: 'Cross-origin request refused.' }
  return { ok: true }
}
