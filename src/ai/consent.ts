/** Whether =AI() may run for a workbook (pure: used by src/ai/index.ts and tests). */
import { authoredHere } from '../security/provenance'

/** A formula that calls AI(...), not a cell like AI1 or a name ending in AI. */
const AI_CALL = /(^|[^A-Za-z0-9_.$]|_xlfn\.)AI\s*\(/i

/**
 * Whether =AI() may call Claude for a workbook without asking: only for one the user started
 * in this session. Decided by where the workbook came from (src/security/provenance.ts), not by
 * its contents: a call can hide in a defined name, a LAMBDA, a conditional format or validation
 * rule, `_xlfn.AI(`, or a cell a collaborator adds later, so scanning formulas cannot tell.
 */
export function aiAllowedWithoutAsking(unitId: string): boolean {
  return authoredHere(unitId)
}

/**
 * Whether a workbook snapshot contains a cell formula that calls AI(). Only a hint, to ask
 * up front instead of at the first call; consent itself is `aiAllowedWithoutAsking`.
 */
export function containsAiFormula(snapshot: { sheets?: Record<string, { cellData?: Record<string, Record<string, { f?: string | null } | null | undefined>> }> }): boolean {
  for (const sheet of Object.values(snapshot.sheets ?? {})) {
    for (const row of Object.values(sheet.cellData ?? {})) {
      for (const cell of Object.values(row ?? {})) if (cell?.f && AI_CALL.test(cell.f)) return true
    }
  }
  return false
}

/**
 * Model review ("Explain this number", "Audit this model") sends formulas, values and labels
 * to Claude. A workbook started here goes without asking; any other asks once per session
 * (`granted` holds the workbooks the user said yes to, in memory only, never in the file).
 */
export function reviewAllowedWithoutAsking(unitId: string, granted: ReadonlySet<string>): boolean {
  return authoredHere(unitId) || granted.has(unitId)
}

/**
 * Asks once per workbook per session before workbook content goes to Claude for a review.
 * `ask` shows the consent bar (src/security/notice.ts in the app) and calls `yes` on Enable.
 */
export class ReviewConsent {
  private readonly granted = new Set<string>()
  private readonly declined = new Set<string>()

  constructor(private readonly ask: (unitId: string, yes: () => void, no: () => void) => void) {}

  allowed(unitId: string): boolean {
    return reviewAllowedWithoutAsking(unitId, this.granted)
  }

  /** Runs `action` now when allowed; otherwise asks and runs it after the user enables. Returns whether it ran now. */
  run(unitId: string, action: () => void): boolean {
    if (this.allowed(unitId)) {
      action()
      return true
    }
    this.ask(unitId, () => {
      this.granted.add(unitId)
      this.declined.delete(unitId)
      action()
    }, () => this.declined.add(unitId))
    return false
  }

  /** The user chose "Not now" for this workbook (asked again on the next request). */
  wasDeclined(unitId: string): boolean {
    return this.declined.has(unitId)
  }
}
