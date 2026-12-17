// Spreads › Settings… page. Talks only to window.spreadsSettings (electron/settings/preload.cjs):
// get() gives booleans and non-secret values, set/clear/test act on one field. Key fields are
// write-only: they are cleared after saving and the value is never read back.
'use strict'

/** @type {{ get(): Promise<any>, set(field: string, value: unknown): Promise<any>, clear(field: string): Promise<any>, test(field: string): Promise<any>, makeDefault(): Promise<any> }} */
const api = /** @type {any} */ (window).spreadsSettings

const $ = (id) => /** @type {HTMLElement} */ (document.getElementById(id))
const input = (id) => /** @type {HTMLInputElement} */ (document.getElementById(id))

const SOURCES = {
  settings: 'API key saved in the Keychain (Settings)',
  environment: 'API key from the environment that started the app',
  'env-file': 'API key from .env.local in the app’s data folder',
  'repo-env-file': 'API key from .env.local in the project folder (development)',
  'sign-in': 'Claude sign-in (ant auth login)',
  token: 'Auth token from the environment',
  none: 'None — save an API key or sign in with ant auth login',
  unknown: 'Unknown — the local server did not answer',
}

const PROVIDERS = {
  none: 'None (no market data)',
  fmp: 'Financial Modeling Prep',
  alphavantage: 'Alpha Vantage',
  polygon: 'Polygon',
}

let busy = false

/** @param {string} id @param {string} text @param {boolean} [error] */
function show(id, text, error = false) {
  const el = $(id)
  el.textContent = text
  el.classList.toggle('error', error)
  el.classList.toggle('ok', !error && text !== '')
}

/** @param {any} state */
function render(state) {
  if (!state) return
  $('ai-source').textContent = SOURCES[state.ai?.source] ?? SOURCES.unknown
  $('ai-key-empty').hidden = !!state.secrets.aiKey
  $('ai-key-saved').hidden = !state.secrets.aiKey
  $('market-key-empty').hidden = !!state.secrets.marketKey
  $('market-key-saved').hidden = !state.secrets.marketKey

  const select = /** @type {HTMLSelectElement} */ ($('market-provider'))
  if (!select.options.length) {
    for (const name of state.providers ?? []) {
      const option = document.createElement('option')
      option.value = name
      option.textContent = PROVIDERS[name] ?? name
      select.append(option)
    }
  }
  select.value = state.values.marketProvider ?? 'none'
  const fx = /** @type {HTMLSelectElement} */ ($('fx-provider'))
  fx.value = state.values.fxProvider ?? ''
  if (document.activeElement !== $('sec-ua')) input('sec-ua').value = state.values.secUserAgent ?? ''
  if (document.activeElement !== $('relay-url')) input('relay-url').value = state.values.relayUrl ?? ''
  input('lan').checked = !!state.values.lan
}

/** Runs one call to the shell with every button disabled; shows its result in `resultId`. */
async function run(resultId, call, okText) {
  if (busy) return null
  busy = true
  document.body.setAttribute('aria-busy', 'true')
  const controls = /** @type {NodeListOf<HTMLButtonElement>} */ (document.querySelectorAll('button, input, select'))
  for (const control of controls) control.disabled = true
  try {
    const reply = await call()
    if (!reply || reply.ok === false) {
      show(resultId, reply?.message ?? 'That did not work.', true)
      return null
    }
    if (reply.state) render(reply.state)
    show(resultId, reply.message ?? okText ?? '', !!reply.warning)
    return reply
  } catch {
    show(resultId, 'The app did not answer. Close Settings and try again.', true)
    return null
  } finally {
    for (const control of controls) control.disabled = false
    document.body.removeAttribute('aria-busy')
    busy = false
  }
}

/** A write-only key field: save, then forget the typed value whatever happened. */
function keyField(field, inputId, resultId, savedText) {
  return async () => {
    const value = input(inputId).value
    input(inputId).value = ''
    if (!value.trim()) {
      show(resultId, 'Paste the key first.', true)
      return
    }
    await run(resultId, () => api.set(field, value), savedText)
  }
}

function wire() {
  $('default-app').addEventListener('click', () => void run('default-app-result', () => api.makeDefault()))
  $('ai-key-save').addEventListener('click', keyField('aiKey', 'ai-key', 'ai-test-result', 'Saved in Keychain.'))
  input('ai-key').addEventListener('keydown', (e) => { if (e.key === 'Enter') $('ai-key-save').click() })
  $('ai-key-remove').addEventListener('click', () => void run('ai-test-result', () => api.clear('aiKey'), 'Removed from the Keychain.'))
  $('ai-test').addEventListener('click', () => void run('ai-test-result', () => api.test('ai')))
  $('ai-signin').addEventListener('click', () => {
    const help = $('ai-signin-help')
    help.hidden = !help.hidden
    $('ai-signin').setAttribute('aria-expanded', String(!help.hidden))
  })

  $('market-provider').addEventListener('change', (e) => void run('market-test-result', () => api.set('marketProvider', /** @type {HTMLSelectElement} */ (e.target).value), 'Provider saved.'))
  $('fx-provider').addEventListener('change', (e) => {
    const value = /** @type {HTMLSelectElement} */ (e.target).value
    void run('market-test-result', () => (value ? api.set('fxProvider', value) : api.clear('fxProvider')), 'Exchange-rate source saved.')
  })
  $('market-key-save').addEventListener('click', keyField('marketKey', 'market-key', 'market-test-result', 'Saved in Keychain.'))
  input('market-key').addEventListener('keydown', (e) => { if (e.key === 'Enter') $('market-key-save').click() })
  $('market-key-remove').addEventListener('click', () => void run('market-test-result', () => api.clear('marketKey'), 'Removed from the Keychain.'))
  $('market-test').addEventListener('click', () => void run('market-test-result', () => api.test('market')))

  $('sec-ua-save').addEventListener('click', () => void run('sec-ua-result', () => api.set('secUserAgent', input('sec-ua').value), 'Saved.'))
  $('sec-ua-clear').addEventListener('click', () => void run('sec-ua-result', () => api.clear('secUserAgent'), 'Cleared.'))

  $('relay-save').addEventListener('click', () => void run('relay-result', () => api.set('relayUrl', input('relay-url').value), 'Relay saved. Share… › Internet uses it.'))
  $('relay-clear').addEventListener('click', () => void run('relay-result', () => api.clear('relayUrl'), 'Relay removed.'))
  input('lan').addEventListener('change', (e) => void run('lan-result', () => api.set('lan', /** @type {HTMLInputElement} */ (e.target).checked), /** @type {HTMLInputElement} */ (e.target).checked ? 'LAN sharing is on.' : 'LAN sharing is off.'))
}

async function start() {
  if (!api) {
    const error = $('global-error')
    error.textContent = 'Settings can only be opened from the Spreads menu.'
    error.hidden = false
    return
  }
  wire()
  try {
    render(await api.get())
  } catch {
    const error = $('global-error')
    error.textContent = 'Settings could not be read.'
    error.hidden = false
  }
}

void start()
