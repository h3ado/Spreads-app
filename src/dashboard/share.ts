/**
 * Share dashboard: a collaboration view link (src/collab) with one more flag in
 * the address, `&dashboard=<sheet id>`, so the person who opens it lands in
 * dashboard mode on that sheet. The flag is read before collaboration strips the
 * link from the address, and remembered for the tab (sessionStorage) so a reload
 * of the shared workbook opens the dashboard again.
 */
const KEY = 'spreadsheet.dashboard.link'

/** Adds the dashboard flag to a share link. */
export function dashboardLink(shareUrl: string, sheetId: string): string {
  const [base, hash = ''] = shareUrl.split('#')
  const params = new URLSearchParams(hash)
  params.set('dashboard', sheetId)
  return `${base}#${params.toString()}`
}

/** The dashboard flag in a location hash, if any. */
export function dashboardFlag(hash: string): string | null {
  const params = new URLSearchParams(hash.replace(/^#/, ''))
  const value = params.get('dashboard')
  return value === null ? null : value
}

/** Remembers a flag found in the address (call before collaboration follows the link). */
export function captureDashboardFlag(): void {
  try {
    const flag = dashboardFlag(location.hash)
    if (flag !== null) sessionStorage.setItem(KEY, JSON.stringify({ sheetId: flag, unitId: null }))
  } catch {
    // No storage: the flag only works for this page load.
  }
}

/** The pending or remembered dashboard for a shared workbook that just opened. */
export function dashboardFor(unitId: string): string | null {
  try {
    const raw = sessionStorage.getItem(KEY)
    if (!raw) return null
    const entry = JSON.parse(raw) as { sheetId: string; unitId: string | null }
    if (entry.unitId && entry.unitId !== unitId) return null
    // The first shared workbook opened after following the link claims it.
    sessionStorage.setItem(KEY, JSON.stringify({ sheetId: entry.sheetId, unitId }))
    return entry.sheetId
  } catch {
    return null
  }
}

/** The person left dashboard mode on purpose: a reload shows the workbook. */
export function forgetDashboard(): void {
  try {
    sessionStorage.removeItem(KEY)
  } catch {
    // Nothing to forget.
  }
}
