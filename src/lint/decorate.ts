/**
 * The wavy underline under problems in the editor's text: Univer's text runs for the
 * editor document with `ul: { t: WAVE }` on the problem ranges, keeping the runs Univer's
 * formula highlighter put there (reference colours). Pure apart from Univer's enums.
 */
import { BooleanNumber, type ITextRun, TextDecoration } from '@univerjs/presets'
import type { LintProblem } from './engine'

const WAVE_COLOURS = { warning: { rgb: '#d93025' }, info: { rgb: '#1a73e8' } } as const

/** A run carrying one of our underlines (the app never draws wavy underlines otherwise in the editor). */
export const isOurs = (run: ITextRun): boolean => run.ts?.ul?.t === TextDecoration.WAVE

/** The editor's text runs with wavy underlines on the problem ranges (and none elsewhere). */
export function underlinedRuns(length: number, runs: readonly ITextRun[], problems: readonly LintProblem[]): ITextRun[] {
  const clean = runs.map((run) => {
    if (!isOurs(run)) return run
    const { ul: _ul, ...ts } = run.ts!
    return { ...run, ts }
  })
  const marks = problems.filter((p) => p.end > p.start && p.start < length)
  const cuts = new Set<number>([0, length])
  for (const run of clean) cuts.add(Math.max(0, Math.min(length, run.st))).add(Math.max(0, Math.min(length, run.ed)))
  for (const mark of marks) cuts.add(mark.start).add(Math.min(length, mark.end))
  const points = [...cuts].sort((a, b) => a - b)
  const out: ITextRun[] = []
  for (let i = 0; i < points.length - 1; i++) {
    const st = points[i]
    const ed = points[i + 1]
    if (ed <= st) continue
    const base = clean.find((run) => run.st <= st && run.ed >= ed)
    const mark = marks.find((m) => m.start <= st && m.end >= ed)
    const ts: NonNullable<ITextRun['ts']> = { ...(base?.ts ?? {}) }
    if (mark) ts.ul = { s: BooleanNumber.TRUE, c: BooleanNumber.FALSE, cl: WAVE_COLOURS[mark.severity], t: TextDecoration.WAVE }
    if (!Object.keys(ts).length) continue
    out.push({ ...(base ?? {}), st, ed, ts })
  }
  return out
}

