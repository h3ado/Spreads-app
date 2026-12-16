/**
 * Whether the `window.__*` handles for tests and the console are installed: always in
 * development builds, and in a production build only when the page was opened with `?perf`
 * (the timing tests in tests/e2e/perf*.spec.ts run against the production build). The handles
 * reach nothing a script in the page could not reach anyway; they only save the tests from
 * driving every dialog by hand.
 */
export function testHooks(): boolean {
  if (import.meta.env.DEV) return true
  try {
    return typeof location !== 'undefined' && new URLSearchParams(location.search).has('perf')
  } catch {
    return false
  }
}
