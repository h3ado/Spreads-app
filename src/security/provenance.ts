/**
 * Where each open workbook came from, decided by the app shell when it loads
 * the workbook (src/app/App.tsx), never by anything inside the workbook.
 *
 * Features that run code or spend the user's credentials on a workbook's
 * behalf (script custom functions and buttons, script network access, =AI(),
 * data-connection refresh) trust only workbooks the user started in this
 * browser session. Everything else (a file, a backup or old version, crash
 * recovery, a template saved earlier, a shared workbook) asks first, and the
 * answer is kept in memory for this session only: a workbook can never carry
 * a permission with it.
 */

export type Provenance =
  /** Started here with New (or the blank workbook at start-up). */
  | 'new'
  /** Opened or imported from a file (.sheet, .xlsx, .xlsm, .ods, .csv, …). */
  | 'file'
  /** Opened from stored data: a version, a backup, crash recovery, a template. */
  | 'opened'
  /** A shared workbook (live collaboration): others can change it. */
  | 'collab'
  /** Not recorded (a workbook created around the shell, e.g. by a test): treated like a file. */
  | 'unknown'

const origins = new Map<string, Provenance>()

/** Records where a workbook came from. Call before the workbook is created, so `WorkbookCreated` listeners see it. */
export function setProvenance(unitId: string, provenance: Provenance): void {
  origins.set(unitId, provenance)
}

export function provenanceOf(unitId: string | null | undefined): Provenance {
  return (unitId && origins.get(unitId)) || 'unknown'
}

/** Whether the user started this workbook in this browser session (its contents are their own). */
export function authoredHere(unitId: string | null | undefined): boolean {
  return provenanceOf(unitId) === 'new'
}

/** Words for a notice: "opened from a file", "shared with others". */
export function describeProvenance(provenance: Provenance): string {
  switch (provenance) {
    case 'new': return 'started here'
    case 'file': return 'opened from a file'
    case 'opened': return 'opened from saved data'
    case 'collab': return 'shared with others'
    default: return 'not started here'
  }
}

/** For tests. */
export function resetProvenance(): void {
  origins.clear()
}
