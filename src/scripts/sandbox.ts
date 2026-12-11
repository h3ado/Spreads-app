/**
 * What makes the script worker a sandbox, as plain functions over a global
 * scope object (the worker's `self`; a `vm` context in tests).
 *
 * Layers, from outside in:
 * 1. The worker is a separate thread with no DOM, no access to the page, the
 *    workbook or the app's storage except through the message API.
 * 2. Where the server sets one (dev server, `npm run serve`), the worker
 *    script is served with its own Content-Security-Policy
 *    (server/sandbox-csp.mjs): no connections unless the workbook allows
 *    network, and scripts only from the app's own origin.
 * 3. `lockdown` (here) removes the network and storage APIs from the global
 *    scope and its prototypes before any user code runs, and closes the
 *    doors to compiling new code at run time (eval, Function constructors,
 *    string timers), so a script cannot rebuild a blocked call.
 * 4. `checkSource` refuses dynamic `import()`, the one way to load code (and
 *    send a request) that is syntax rather than a global and so cannot be
 *    removed by lockdown.
 */

/** Removed always. */
const STORAGE_AND_CHANNELS = [
  'importScripts', 'indexedDB', 'caches', 'openDatabase', 'Worker', 'SharedWorker', 'BroadcastChannel',
  'FileReaderSync', 'Notification', 'requestFileSystem', 'webkitRequestFileSystem', 'cookieStore',
]
/** Removed unless the workbook allows its scripts to use the network. */
const NETWORK = ['fetch', 'XMLHttpRequest', 'WebSocket', 'WebSocketStream', 'EventSource', 'WebTransport', 'RTCPeerConnection']

export interface LockdownOptions {
  allowNetwork: boolean
}

export interface Compiler {
  /** Compiles `body` as an async function with these parameter names. */
  compile(name: string, params: string[], body: string): (...args: unknown[]) => Promise<unknown>
  /** Lines the engine puts before the body, for mapping stack lines back to the script. */
  lineOffset: number
}

type Scope = Record<string, unknown> & typeof globalThis

function blocked(name: string, why: string) {
  return function blockedApi(): never {
    throw new Error(`${name} is not available to scripts: ${why}.`)
  }
}

function remove(scope: object, name: string, replacement: unknown): void {
  for (let o: object | null = scope; o; o = Object.getPrototypeOf(o)) {
    if (Object.prototype.hasOwnProperty.call(o, name)) {
      try {
        delete (o as Record<string, unknown>)[name]
      } catch {
        // Non-configurable: overwritten below where possible.
      }
    }
  }
  try {
    Object.defineProperty(scope, name, { value: replacement, writable: false, configurable: false, enumerable: false })
  } catch {
    // Already locked by an earlier call.
  }
}

/**
 * Locks a global scope down and returns a compiler that still works.
 * Call once per scope, before any user code runs.
 */
export function lockdown(scope: Scope, options: LockdownOptions): Compiler {
  // Capture the constructors first: after this, user code cannot reach them.
  const AsyncFunction = Object.getPrototypeOf(scope.eval('(async function () {})')).constructor as new (...args: string[]) => (...args: unknown[]) => Promise<unknown>

  for (const name of STORAGE_AND_CHANNELS) remove(scope, name, blocked(name, 'scripts run in a sandbox without storage or other threads'))
  if (!options.allowNetwork) {
    for (const name of NETWORK) remove(scope, name, blocked(name, 'this workbook does not allow its scripts to use the network (Scripts > Allow network)'))
  }
  // navigator.serviceWorker and navigator.sendBeacon can reach outside the worker.
  const navigator = scope.navigator as object | undefined
  if (navigator) {
    for (const name of ['serviceWorker', 'sendBeacon', 'storage']) remove(navigator, name, undefined)
  }

  // No compiling code from strings at run time.
  const noEval = blocked('eval', 'compiling code from text at run time is turned off in scripts')
  const functionPrototypes = [
    (scope.Function as FunctionConstructor).prototype,
    Object.getPrototypeOf(scope.eval('(async function () {})')),
    Object.getPrototypeOf(scope.eval('(function* () {})')),
    Object.getPrototypeOf(scope.eval('(async function* () {})')),
  ]
  for (const proto of functionPrototypes) {
    try {
      Object.defineProperty(proto, 'constructor', { value: noEval, writable: false, configurable: false })
    } catch {
      // Already locked.
    }
  }
  const compileProbe = (params: string[], body: string) => new AsyncFunction(...params, body)
  // Measure how many lines the engine adds before the body (2 in V8 and SpiderMonkey).
  let lineOffset = 2
  try {
    const probe = compileProbe([], 'throw new Error("probe")\n//# sourceURL=__probe__.js')
    probe().catch((error: Error) => {
      const m = /__probe__\.js:(\d+)/.exec(String(error?.stack))
      if (m) lineOffset = Number(m[1]) - 1
    })
  } catch {
    // Keep the default.
  }
  remove(scope, 'eval', noEval)
  remove(scope, 'Function', noEval)
  for (const timer of ['setTimeout', 'setInterval'] as const) {
    const original = scope[timer] as (handler: unknown, ...rest: unknown[]) => number
    if (typeof original !== 'function') continue
    const safe = (handler: unknown, ...rest: unknown[]) => {
      if (typeof handler !== 'function') throw new Error(`${timer} needs a function, not text.`)
      return original.call(scope, handler, ...rest)
    }
    try {
      Object.defineProperty(scope, timer, { value: safe, writable: false, configurable: false })
    } catch {
      // Already locked.
    }
  }
  return {
    compile: (name, params, body) => compileProbe(params, `${body}\n//# sourceURL=${name}`),
    get lineOffset() {
      return lineOffset
    },
  }
}

// ------------------------------------------------------------------ source checks

/**
 * Blanks out comments, string and template text and regular expressions, so
 * that what is left is code. Positions (and line breaks) are kept.
 * Template substitutions (`${…}`) stay as code.
 */
export function codeOnly(source: string): string {
  const out = source.split('')
  const blank = (from: number, to: number) => {
    for (let i = from; i < to; i++) if (out[i] !== '\n') out[i] = ' '
  }
  let i = 0
  const templateDepth: number[] = []
  let braceDepth = 0
  let lastSignificant = ''
  while (i < source.length) {
    const c = source[i]
    const n = source[i + 1]
    if (c === '/' && n === '/') {
      const end = source.indexOf('\n', i)
      const stop = end < 0 ? source.length : end
      blank(i, stop)
      i = stop
      continue
    }
    if (c === '/' && n === '*') {
      const end = source.indexOf('*/', i + 2)
      const stop = end < 0 ? source.length : end + 2
      blank(i, stop)
      i = stop
      continue
    }
    if (c === '"' || c === "'") {
      let j = i + 1
      while (j < source.length && source[j] !== c && source[j] !== '\n') j += source[j] === '\\' ? 2 : 1
      blank(i + 1, Math.min(j, source.length))
      i = j + 1
      lastSignificant = 'x'
      continue
    }
    if (c === '`' || (c === '}' && templateDepth.length && templateDepth[templateDepth.length - 1] === braceDepth)) {
      if (c === '}') templateDepth.pop()
      let j = i + 1
      while (j < source.length && source[j] !== '`' && !(source[j] === '$' && source[j + 1] === '{')) j += source[j] === '\\' ? 2 : 1
      blank(i + 1, Math.min(j, source.length))
      if (source[j] === '$') {
        templateDepth.push(braceDepth)
        i = j + 2
      } else i = j + 1
      lastSignificant = 'x'
      continue
    }
    // A regular expression literal can follow an operator or the start; a division follows a value.
    if (c === '/' && (!lastSignificant || /[(,=:[!&|?{};+\-*%<>~^]/.test(lastSignificant))) {
      let j = i + 1
      let inClass = false
      while (j < source.length && source[j] !== '\n' && (inClass || source[j] !== '/')) {
        if (source[j] === '\\') j++
        else if (source[j] === '[') inClass = true
        else if (source[j] === ']') inClass = false
        j++
      }
      blank(i + 1, Math.min(j, source.length))
      i = j + 1
      lastSignificant = 'x'
      continue
    }
    if (c === '{') braceDepth++
    if (c === '}') braceDepth--
    if (!/\s/.test(c)) lastSignificant = c
    i++
  }
  return out.join('')
}

export interface SourceProblem {
  message: string
  line: number
  column: number
}

/** Problems that stop a script from running at all. */
export function checkSource(source: string): SourceProblem | null {
  const code = codeOnly(source)
  const match = /(^|[^.\w$])import\s*\(/.exec(code)
  if (match) {
    const at = match.index + match[1].length
    const before = source.slice(0, at)
    const line = before.split('\n').length
    const column = at - before.lastIndexOf('\n')
    return { message: 'import() is not available to scripts: they cannot load code from elsewhere.', line, column }
  }
  if (/(^|[^.\w$])import\s+[\w{*'"]/m.test(code) || /(^|\n)\s*export\s/.test(code)) {
    const m = /(^|[^.\w$])(import|export)\s/m.exec(code)!
    const at = m.index + m[1].length
    const before = source.slice(0, at)
    return { message: 'Scripts are plain scripts, not modules: import and export are not available.', line: before.split('\n').length, column: at - before.lastIndexOf('\n') }
  }
  return null
}

/** Finds the script's own frame in an error's stack: 1-based line and column in the script. */
export function scriptPosition(stack: string | undefined, fileName: string, lineOffset: number): { line: number; column: number } | null {
  if (!stack) return null
  const escaped = fileName.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
  const m = new RegExp(`${escaped}:(\\d+):(\\d+)`).exec(stack)
  if (!m) return null
  const line = Number(m[1]) - lineOffset
  return line >= 1 ? { line, column: Number(m[2]) } : null
}
