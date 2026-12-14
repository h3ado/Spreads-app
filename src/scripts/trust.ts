/**
 * What the user allowed a workbook's scripts to do in this session. Pure and
 * in memory: nothing here is ever saved with a workbook, so a file, backup or
 * collaborator cannot hand its scripts a permission.
 *
 * - Custom functions (`@customfunction`) run by themselves when formulas
 *   recalculate, so a workbook the user did not start here (src/security/provenance.ts)
 *   keeps them off until the user enables its scripts ("Enable scripts" bar),
 *   as Excel does with "Enable Content". Buttons that run scripts wait too.
 * - Network access for scripts is off for every workbook until the user turns
 *   it on in the Scripts panel.
 *
 * Both are tied to the scripts as they were when the user said yes (a
 * fingerprint of their names and sources). The user's own later edits carry
 * the permission along; a change from a collaborator, or a reload with other
 * scripts, does not, so the user is asked again.
 */
import type { ScriptsState } from './model'

/** Identifies a set of scripts by their names, languages and sources. */
export function scriptsFingerprint(state: Pick<ScriptsState, 'scripts'>): string {
  return JSON.stringify(state.scripts.map((s) => [s.name, s.language, s.source]))
}

const EMPTY = scriptsFingerprint({ scripts: [] })

export class ScriptTrust {
  private readonly current = new Map<string, string>()
  private readonly enabled = new Map<string, string>()
  private readonly network = new Map<string, string>()
  private readonly dismissed = new Map<string, string>()

  /** `authoredHere`: workbooks the user started in this session, whose functions run without asking. */
  constructor(private readonly authoredHere: (unitId: string) => boolean) {}

  /**
   * Notes the unit's scripts after a load or change. `local`: the user changed
   * them here (edits, undo), so what they allowed follows the change.
   */
  observe(unitId: string, fingerprint: string, local: boolean): void {
    const before = this.current.get(unitId) ?? EMPTY
    this.current.set(unitId, fingerprint)
    if (!local || before === fingerprint) return
    for (const grants of [this.enabled, this.network]) {
      if (grants.get(unitId) === before) grants.set(unitId, fingerprint)
    }
  }

  /** Whether the unit's custom functions and script buttons may run. */
  scriptsEnabled(unitId: string, fingerprint: string): boolean {
    return this.authoredHere(unitId) || this.enabled.get(unitId) === fingerprint
  }

  enableScripts(unitId: string, fingerprint: string): void {
    this.enabled.set(unitId, fingerprint)
    this.current.set(unitId, fingerprint)
  }

  /** Whether the unit's scripts may use the network (never by default). */
  networkAllowed(unitId: string, fingerprint: string): boolean {
    return this.network.get(unitId) === fingerprint
  }

  setNetwork(unitId: string, fingerprint: string, allow: boolean): void {
    if (allow) this.network.set(unitId, fingerprint)
    else this.network.delete(unitId)
    this.current.set(unitId, fingerprint)
  }

  /** "Not now" on the bar: not asked again for these scripts in this session. */
  dismiss(unitId: string, fingerprint: string): void {
    this.dismissed.set(unitId, fingerprint)
  }

  wasDismissed(unitId: string, fingerprint: string): boolean {
    return this.dismissed.get(unitId) === fingerprint
  }
}
