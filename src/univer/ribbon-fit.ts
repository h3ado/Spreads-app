/**
 * Excel-style collapsing ribbon groups (Excel ribbon style only). When a tab's groups do not fit
 * the toolbar, they shrink step by step instead of falling into Univer's "More" menu:
 *
 *   full      → as laid out in src/univer/ribbon-layout.ts
 *   compact   → large buttons become small ones with their names, stacked three high
 *   icons     → small buttons lose their names (icon only; the tooltip and accessible name stay)
 *   collapsed → the whole group is one large button (group icon, caption, ▾) that opens the
 *               group's own buttons in a popover (src/univer/ribbon-fit-dom.ts)
 *
 * Shrinking goes level by level over the groups in a priority order (`shrinkOrder`: by default
 * the rightmost group first; per tab some groups are kept whole longest, e.g. Clipboard, Font and
 * Alignment on Start). Only steps that actually save width are taken, so the total width falls
 * with every step and the chosen states only ever shrink as the toolbar narrows. Univer's "More"
 * menu is still there for widths where even every group collapsed does not fit (~600 px).
 *
 * This file is pure (decision, layouts, generated CSS, the width cache), apart from
 * `measureGroupWidths`, the small DOM measurer. Checked in tests/univer/ribbon-fit.test.ts.
 */
import { FIELDS, placeGroup, RIBBON_ROWS, type RibbonCell, type RibbonColumn, type RibbonGroupSpec } from './ribbon-layout'

export const FIT_STATES = ['full', 'compact', 'icons', 'collapsed'] as const
export type FitState = (typeof FIT_STATES)[number]

/** A group's width in each state (index = FIT_STATES index). */
export interface FitGroup {
  key: string
  widths: readonly number[]
}

export interface FitStep {
  key: string
  state: FitState
}

export interface FitDecision {
  states: Record<string, FitState>
  /** Steps taken (a prefix of `fitSteps`); pass back as `previousSteps` next time. */
  steps: number
  /** Total width of the groups in the chosen states. */
  width: number
  /** Whether the groups fit (if not, every step was taken and Univer's More menu takes the rest). */
  fits: boolean
}

/** Per tab: groups kept whole longest (shrunk last, rightmost of them first) and groups shrunk first. */
export interface TabPriority {
  first?: readonly string[]
  last?: readonly string[]
}

export const TAB_PRIORITIES: Readonly<Record<string, TabPriority>> = {
  'ribbon.start': { last: ['ribbon.start.history', 'ribbon.start.format', 'ribbon.start.layout'] },
  'ribbon.insert': { last: ['ribbon.insert.tables', 'ribbon.insert.charts'] },
  'ribbon.formulas': { last: ['ribbon.formulas.basic'] },
  'ribbon.data': { last: ['ribbon.data.connections', 'ribbon.data.organization'] },
}

/** Extra room needed before a group grows back, so a width at a boundary does not flip states. */
export const FIT_HYSTERESIS = 12

/**
 * The order groups shrink in: groups named `first`, then the rest from the right end leftwards,
 * then the `last` groups (also rightmost first). `keys` are in display order.
 */
export function shrinkOrder(keys: readonly string[], priority: TabPriority = {}): string[][] {
  const first = (priority.first ?? []).filter((k) => keys.includes(k))
  const last = new Set(priority.last ?? [])
  const middle = [...keys].reverse().filter((k) => !last.has(k) && !first.includes(k))
  const protectedKeys = [...keys].reverse().filter((k) => last.has(k) && !first.includes(k))
  return [[...first, ...middle], protectedKeys].filter((tier) => tier.length > 0)
}

/**
 * Every shrinking step in order: per tier (see `shrinkOrder`), each level (compact, icons,
 * collapsed) over the tier's groups. A step that would not make its group narrower is left out.
 */
export function fitSteps(groups: readonly FitGroup[], tiers: readonly (readonly string[])[]): FitStep[] {
  const byKey = new Map(groups.map((g) => [g.key, g]))
  const current = new Map(groups.map((g) => [g.key, g.widths[0] ?? 0]))
  const steps: FitStep[] = []
  for (const tier of tiers) {
    for (let level = 1; level < FIT_STATES.length; level++) {
      for (const key of tier) {
        const group = byKey.get(key)
        if (!group) continue
        const width = group.widths[level]
        if (width === undefined || !(width < current.get(key)! - 0.5)) continue
        current.set(key, width)
        steps.push({ key, state: FIT_STATES[level] })
      }
    }
  }
  return steps
}

/** Total width after each prefix of the steps (index = steps taken). */
export function stepTotals(groups: readonly FitGroup[], steps: readonly FitStep[]): number[] {
  const index = new Map(groups.map((g) => [g.key, g]))
  const current = new Map(groups.map((g) => [g.key, g.widths[0] ?? 0]))
  let total = [...current.values()].reduce((a, b) => a + b, 0)
  const totals = [total]
  for (const step of steps) {
    const width = index.get(step.key)!.widths[FIT_STATES.indexOf(step.state)]
    total += width - current.get(step.key)!
    current.set(step.key, width)
    totals.push(total)
  }
  return totals
}

/**
 * Chooses each group's state for the available width: the fewest steps that fit. Growing back
 * (fewer steps than `previousSteps`) needs `hysteresis` px to spare, so a width at a boundary
 * does not make groups flip between two states.
 */
export function decideFit(
  groups: readonly FitGroup[],
  available: number,
  options: { order?: readonly (readonly string[])[]; previousSteps?: number; hysteresis?: number } = {},
): FitDecision {
  const order = options.order ?? shrinkOrder(groups.map((g) => g.key))
  const steps = fitSteps(groups, order)
  const totals = stepTotals(groups, steps)
  let k = totals.findIndex((t) => t <= available)
  const fits = k >= 0
  if (!fits) k = steps.length
  const previous = options.previousSteps
  if (fits && previous !== undefined && k < previous) {
    const margin = options.hysteresis ?? FIT_HYSTERESIS
    const limit = Math.min(previous, steps.length)
    let chosen = limit
    for (let i = k; i <= limit; i++) {
      if (totals[i] <= available - margin) {
        chosen = i
        break
      }
    }
    k = chosen
  }
  const states: Record<string, FitState> = Object.fromEntries(groups.map((g) => [g.key, 'full' as FitState]))
  for (const step of steps.slice(0, k)) states[step.key] = step.state
  return { states, steps: k, width: totals[k], fits }
}

// ------------------------------------------------------------------ layouts and CSS per state

/** A column group's compact layout: runs of large buttons become stacks of up to three small ones. Null when nothing changes. */
export function compactColumns(group: RibbonGroupSpec): RibbonColumn[] | null {
  if (group.rows || !group.columns || !group.columns.some((c) => !Array.isArray(c))) return null
  const out: RibbonColumn[] = []
  let run: RibbonCell[] = []
  const flush = () => {
    for (let i = 0; i < run.length; i += RIBBON_ROWS) out.push(run.slice(i, i + RIBBON_ROWS))
    run = []
  }
  for (const col of group.columns) {
    if (Array.isArray(col)) {
      flush()
      out.push(col)
    } else run.push({ ...col, size: 'S' })
  }
  flush()
  return out
}

const quote = (text: string) => `"${text.replace(/["\\]/g, (c) => `\\${c}`)}"`
const groupSelector = (key: string) => `[data-u-comp='ribbon-grid-group'][data-group-key=${quote(key)}]`
const GRID = `>[data-testid='ribbon-grid-group-grid']`

export interface FitOpen {
  key: string
  x: number
  y: number
}

/**
 * The CSS for groups in a state other than full (keyed by group key, so it holds for a group
 * element Univer has just re-created). `specs` gives the compact layouts; groups missing from it
 * (unknown to the table) only lose their names or collapse.
 */
export function fitCss(states: Readonly<Record<string, FitState>>, specs: ReadonlyMap<string, RibbonGroupSpec>, open?: FitOpen | null): string {
  const rules: string[] = []
  const of = (state: FitState) => Object.keys(states).filter((k) => states[k] === state)
  const small = [...of('compact'), ...of('icons')]
  const icons = of('icons')
  const collapsed = of('collapsed')
  const list = (keys: string[]) => `:is(${keys.map(groupSelector).join(',')})`

  // Compact places: each large button as a small cell (the doubled attribute outranks ribbonCss's rule).
  for (const key of small) {
    const spec = specs.get(key)
    const columns = spec && compactColumns(spec)
    if (!spec || !columns) continue
    const sel = `${groupSelector(key)}[data-group-key]`
    for (const [id, place] of placeGroup({ ...spec, columns })) {
      rules.push(`${sel}${GRID}>div:has([data-u-command=${quote(id)}]){grid-area:${place.row}/${place.column}/span ${place.rowSpan}/span ${place.columnSpan}!important}`)
    }
  }
  if (small.length) {
    // Univer draws large buttons as a column (icon over name, fixed width); lay them out as small ones.
    const s = list(small)
    const large = `[data-u-command].univer-flex-col`
    rules.push(
      `${s}${GRID}>div:has(${large}){width:auto!important;min-width:0!important}`,
      `${s} ${large},${s} ${large}>button:first-child{flex-direction:row!important;justify-content:flex-start!important;align-items:center!important;gap:4px!important;padding:0 4px!important;min-width:0!important;height:100%!important;white-space:nowrap!important;line-height:normal!important;text-align:start!important}`,
      `${s} ${large}>svg,${s} ${large}>button:first-child>svg{width:16px!important;height:16px!important;font-size:16px!important;flex:none}`,
      `${s} ${large}>div{display:flex!important;align-items:center!important;height:auto!important;white-space:nowrap!important;gap:2px!important}`,
      `${s} ${large}>button:first-child{padding-bottom:0!important}`,
      `${s} ${large}>button+button{position:static!important;width:16px!important;height:100%!important;flex:none!important;border-radius:4px!important}`,
    )
  }
  if (icons.length) {
    // Icon only: the names go (the accessible names stay), except on fields such as the font list.
    const i = list(icons)
    const notField = [...FIELDS].map((id) => `:not([data-u-command=${quote(id)}])`).join('')
    rules.push(
      `${i} [data-u-command]${notField}:has(>svg)>span,${i} [data-u-command]${notField}>button:first-child:has(>svg)>span,${i} [data-u-command][role=button]${notField}:has(>svg)>div>span{display:none!important}`,
      `${i} [data-u-command]${notField}:has(>svg),${i} [data-u-command]${notField}>button:first-child:has(>svg){gap:0!important}`,
      // A button with a reserved width (the Scenario picker's 132px) gives it up with its name:
      // otherwise an icon sat alone in the middle of an empty box.
      `${i}${GRID}>div:has([data-u-command]${notField}),${i} [data-u-command]${notField}{width:auto!important;min-width:0!important}`,
    )
  }
  if (collapsed.length) {
    // One large button: its size comes from this ::before (the caption and ▾ under room for the
    // icon), so the width is right the moment Univer draws the group; the real button sits over it.
    const c = list(collapsed)
    rules.push(
      `${c}${GRID}{display:none!important}`,
      `${c}::after{display:none!important}`,
      `${c}::before{content:var(--sa-group-caption,'') ' \\25BE';grid-row:1/span 2;grid-column:1;visibility:hidden;display:block;box-sizing:border-box;width:max-content;max-width:${COLLAPSED_MAX_WIDTH}px;padding:${COLLAPSED_ICON_ROOM}px 8px 0;font-size:12px;line-height:14px;text-align:center;white-space:normal;overflow-wrap:break-word}`,
    )
  }
  if (open && states[open.key] === 'collapsed') {
    // The open group's own buttons, shown as a popover under its button (the elements stay where
    // Univer put them, so its handlers, dropdowns and re-renders keep working).
    rules.push(
      `${groupSelector(open.key)}[data-group-key]${GRID}{display:grid!important;position:fixed!important;left:${Math.round(open.x)}px!important;top:${Math.round(open.y)}px!important;z-index:1060!important;height:auto!important;padding:6px!important;background:var(--sa-bg)!important;color:var(--sa-text);border:1px solid var(--sa-border);border-radius:6px;box-shadow:0 6px 20px var(--sa-shadow)}`,
    )
  }
  return rules.join('\n')
}

/** The ::before box a collapsed group is sized by (src/univer/ribbon-excel.css styles the button the same). */
export const COLLAPSED_MAX_WIDTH = 96
export const COLLAPSED_ICON_ROOM = 36

// ------------------------------------------------------------------ width cache

/**
 * Measured widths per group, state and density bucket (Univer narrows some fields at density 1),
 * for one environment (theme, zoom, fonts, ribbon style…): a new environment clears it.
 */
export class FitWidthCache {
  private env = ''
  private readonly map = new Map<string, number[]>()

  /** Clears the cache when the environment changed; returns whether it did. */
  setEnvironment(env: string): boolean {
    if (env === this.env) return false
    this.env = env
    this.map.clear()
    return true
  }

  get(key: string, bucket: number | string): number[] | undefined {
    return this.map.get(`${bucket}|${key}`)
  }

  set(key: string, bucket: number | string, widths: number[]): void {
    this.map.set(`${bucket}|${key}`, widths)
  }

  /** Checks a width read now against the cached one for that state; a mismatch clears the cache. */
  verify(key: string, bucket: number | string, state: FitState, actual: number, tolerance = 1): boolean {
    const cached = this.get(key, bucket)?.[FIT_STATES.indexOf(state)]
    if (cached === undefined) return true
    if (Math.abs(cached - actual) <= tolerance) return true
    this.map.clear()
    return false
  }

  clear(): void {
    this.map.clear()
  }

  get size(): number {
    return this.map.size
  }
}

// ------------------------------------------------------------------ the DOM measurer

/**
 * Widths of the given group elements in every state: one style change and one layout read per
 * state (not per group), restoring `restoreCss` afterwards. `applyCss` sets the fit style sheet.
 */
export function measureGroupWidths(
  elements: ReadonlyMap<string, Element>,
  specs: ReadonlyMap<string, RibbonGroupSpec>,
  applyCss: (css: string) => void,
  restoreCss: string,
): Map<string, number[]> {
  const out = new Map<string, number[]>([...elements.keys()].map((k) => [k, [] as number[]]))
  for (const state of FIT_STATES) {
    applyCss(state === 'full' ? '' : fitCss(Object.fromEntries([...elements.keys()].map((k) => [k, state])), specs))
    for (const [key, el] of elements) out.get(key)!.push(el.getBoundingClientRect().width)
  }
  applyCss(restoreCss)
  return out
}
