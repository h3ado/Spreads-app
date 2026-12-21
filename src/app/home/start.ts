/**
 * "Show Home at start" in the browser (localStorage `spreads.home`). In the desktop app the shell
 * decides instead (electron/mac-polish.cjs `shouldShowWelcome`, userData/welcome.json).
 *
 * On unless turned off. Automated browsers (navigator.webdriver: the e2e and perf tests) start
 * without Home unless the setting was stored explicitly, so a test sees the workbook first; the
 * Home page's own spec stores it. Pages opened for something else never show it: a share or
 * relay link (#…) or a query (?perf, ?page=…); files the OS hands the installed app close it
 * (App.tsx).
 */
const KEY = 'spreads.home'

function stored(): boolean | null {
  try {
    const raw = JSON.parse(localStorage.getItem(KEY) ?? 'null') as { atStart?: unknown } | null
    return typeof raw?.atStart === 'boolean' ? raw.atStart : null
  } catch {
    return null
  }
}

export function webHomeAtStartSetting(): boolean {
  return stored() ?? !(typeof navigator !== 'undefined' && navigator.webdriver)
}

export function setWebHomeAtStart(show: boolean): void {
  try {
    localStorage.setItem(KEY, JSON.stringify({ atStart: show }))
  } catch {
    // No storage: the choice lasts until the page closes.
  }
}

/** Whether this page load starts on Home. */
export function webShowsHomeAtStart(): boolean {
  if (typeof location === 'undefined' || location.hash || location.search) return false
  return webHomeAtStartSetting()
}
