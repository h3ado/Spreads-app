/**
 * Removes anything personal from an error message or stack before it is stored in the
 * local error log: file paths (macOS, Linux, Windows, file: URLs), e-mail addresses, URLs
 * (query strings and fragments always; everything but the app's own origin), tokens and
 * secrets, long digit runs, quoted text that is not an identifier, formulas and sheet names.
 *
 * Errs on the side of removing too much: a log entry only has to say which code failed.
 * Pure; checked in tests/diagnostics/scrub.test.ts.
 */

export interface ScrubOptions {
  /** URLs on this origin (the app's own) keep their path, so stack frames stay readable. */
  appOrigin?: string | null
  /** Longest result; longer text is cut with "…". */
  max?: number
}

const LOOPBACK = /^https?:\/\/(?:localhost|127\.0\.0\.1|\[::1\])(?::\d+)?$/i

/** Parts of the app's own code inside a local path: what follows is kept. */
const APP_MARKERS = ['/app.asar/', '/electron/', '/server/', '/node_modules/', '/src/', '/dist/']

function scrubPath(match: string): string {
  const normal = match.replace(/\\/g, '/')
  for (const marker of APP_MARKERS) {
    const at = normal.indexOf(marker)
    if (at >= 0) return `<app>${normal.slice(at)}`
  }
  return '<path>'
}

function scrubUrl(url: string, appOrigin: string | null): string {
  const m = /^([a-z][a-z0-9+.-]*:\/\/[^/?#\s]*)([^?#\s]*)(\?[^#\s]*)?(#\S*)?$/i.exec(url)
  if (!m) return '<url>'
  const [, origin, path] = m
  const own = (appOrigin && origin.toLowerCase() === appOrigin.toLowerCase()) || LOOPBACK.test(origin)
  if (!own) return '<url>'
  // Keep the path (a module or chunk name, and the line:column after it); drop the query and fragment.
  return `${origin}${path}${m[3] ? '?<query>' : ''}${m[4] ? '#<fragment>' : ''}`
}

/** Text inside quotes is kept only when it looks like a name in code (a property, a function, an id) or is already a placeholder. */
function scrubQuoted(open: string, inner: string, close: string): string {
  const codeName = /^[A-Za-z_$][\w$.-]{0,40}$/.test(inner)
    // camelCase, snake_case, dotted.ids, $vars, or one short lower-case word ('length', 'map'); a capitalised word may be a name or a sheet.
    && (/[a-z][A-Z]|[_.$]/.test(inner) || /^[a-z][a-z-]{0,23}$/.test(inner))
  if (codeName || /^(?:<[a-z]+>[\\/!:\w$.-]*)+$/.test(inner)) return `${open}${inner}${close}`
  return `${open}<text>${close}`
}

const RULES: Array<[RegExp, (substring: string, ...groups: string[]) => string]> = [
  // Secrets first, before the URL rule cuts them up.
  [/\b(Bearer|Basic|Token)\s+[A-Za-z0-9._~+/=-]+/gi, (_m, scheme) => `${scheme} <token>`],
  [/\b(sk-[A-Za-z0-9_-]{8,}|ghp_[A-Za-z0-9]{8,}|xox[abpr]-[A-Za-z0-9-]{8,}|AKIA[A-Z0-9]{12,}|eyJ[A-Za-z0-9_-]{8,}\.[A-Za-z0-9._-]+)/g, () => '<secret>'],
  // file: URLs are local paths.
  [/\bfile:\/\/[^\s'"<>()]+/gi, (m) => scrubPath(decodeSafe(m.replace(/^file:\/\//i, '')))],
  // Any other URL.
  [/\b[a-z][a-z0-9+.-]*:\/\/[^\s'"<>()]+/gi, (m) => {
    // A stack frame's ":line:column" stays with the URL it follows.
    const tail = /(:\d+){1,2}$/.exec(m)?.[0] ?? ''
    return scrubUrl(m.slice(0, m.length - tail.length), currentOrigin) + tail
  }],
  // name=value secrets (after the URL rules, which drop whole query strings).
  [/\b(api[_-]?key|access[_-]?token|auth(?:orization)?|token|secret|password|passwd|pwd|session|cookie|key|sig|signature)(["']?\s*[:=]\s*["']?)[^\s"'&,;)]+/gi, (_m, name, sep) => `${name}${sep}<secret>`],
  // Server variables and Settings › API keys fields (MARKET_API_KEY=…, "marketKey":"…"): \b above does not split SNAKE_CASE names.
  [/\b([A-Z][A-Z0-9_]*?_(?:API_KEY|AUTH_TOKEN|TOKEN|SECRET|USER_AGENT)|anthropicKey|marketKey|secUserAgent)(["']?\s*[:=]\s*["']?)[^\s"'&,;)]+/g, (_m, name, sep) => `${name}${sep}<secret>`],
  // A query string on its own.
  [/\?[\w%.-]+=[^\s'"<>()]*/g, () => '?<query>'],
  // E-mail addresses.
  [/[A-Za-z0-9._%+-]+@[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)+/g, () => '<email>'],
  // Windows paths: drive letters and network shares (may contain spaces, so they run to the end of the text or a quote).
  [/(?:\b[A-Za-z]:|\\\\[^\\\s]+)\\[^\n'"<>|*?]*/g, (m) => scrubPath(m.replace(/[\s.,;)]+$/, ''))],
  // POSIX paths under the usual personal or system folders, and ~/…
  [/(?:(?<![\w/.])~|\/(?:Users|home|private|var|tmp|Volumes|mnt|media|opt|root|etc|run|srv|Library|Applications))(?:\/[^/\n'"<>():]*)+/g, (m) => scrubPath(m)],
  // Formulas (=SUM(A1:B2), =A2.Price) and sheet references (Sheet1!A1, 'My sheet'!A1).
  [/(^|[\s(,:])=[A-Za-z_][\w.]*(?:\([^\n]*\)|[!:.\w$]*)/g, (_m, lead) => `${lead}<formula>`],
  [/(?:'[^'\n]{1,100}'|\b[\w.]{1,100})!(?=\$?[A-Z]{1,3}\$?\d|\$?[A-Z]{1,3}:|\$?\d+:)/g, () => '<sheet>!'],
  // Quoted text (cell values and file names show up in messages this way).
  [/((?<![A-Za-z])')([^'\n]{1,400})('(?![A-Za-z]))/g, (_m, a, inner, b) => scrubQuoted(a, inner, b)],
  [/(")([^"\n]{1,400})(")/g, (_m, a, inner, b) => scrubQuoted(a, inner, b)],
  [/(“)([^”\n]{1,400})(”)/g, (_m, a, inner, b) => scrubQuoted(a, inner, b)],
  [/(‘)([^’\n]{1,400})(’)/g, (_m, a, inner, b) => scrubQuoted(a, inner, b)],
  // Long opaque tokens (share-link tokens, ids, hashes).
  [/\b[A-Za-z0-9_-]{32,}\b/g, () => '<token>'],
  // Long digit runs (account, card and phone numbers), also grouped with spaces or dashes; a stack frame's
  // ":line:column" is left alone.
  [/(?<![:\d<])\b\d(?:[ -]?\d){5,}\b/g, () => '<number>'],
]

let currentOrigin: string | null = null

function decodeSafe(text: string): string {
  try {
    return decodeURIComponent(text)
  } catch {
    return text
  }
}

/** The page's own origin, when there is a page. */
export function defaultAppOrigin(): string | null {
  try {
    return typeof location !== 'undefined' && /^https?:$/.test(location.protocol) ? location.origin : null
  } catch {
    return null
  }
}

/** Scrubs one piece of text (a message, a stack, a context line). Never throws. */
export function scrub(text: unknown, options: ScrubOptions = {}): string {
  try {
    let out = typeof text === 'string' ? text : String(text ?? '')
    currentOrigin = options.appOrigin === undefined ? defaultAppOrigin() : options.appOrigin
    for (const [pattern, replace] of RULES) out = out.replace(pattern, replace as (substring: string, ...args: unknown[]) => string)
    const max = options.max ?? 4096
    return out.length > max ? `${out.slice(0, max - 1)}…` : out
  } catch {
    return '<unreadable>'
  } finally {
    currentOrigin = null
  }
}

/** A stack trace, scrubbed and trimmed to about 4 KB (whole lines). */
export function scrubStack(stack: unknown, options: ScrubOptions = {}): string | undefined {
  if (typeof stack !== 'string' || !stack) return undefined
  const max = options.max ?? 4096
  const lines = scrub(stack, { ...options, max: Number.MAX_SAFE_INTEGER }).split('\n')
  const kept: string[] = []
  let size = 0
  for (const line of lines) {
    if (size + line.length + 1 > max) {
      kept.push(`… ${lines.length - kept.length} more lines`)
      break
    }
    kept.push(line)
    size += line.length + 1
  }
  return kept.join('\n')
}
