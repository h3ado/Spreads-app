/**
 * Undo boundaries of a task's steps. Each step's approved changes are applied as one
 * undo group (src/ai/tools/write.ts), which Univer's undo service keeps as ONE entry
 * on the workbook's undo stack. Around the apply the top entry is recorded before and
 * after, so "Undo task" can check, before undoing anything, that the task's entries
 * are still the top of the stack in order: if the user changed or undid something
 * since (or between steps), undoing would take their change too, so it is refused.
 */
import type { Injector } from '@univerjs/presets'
import { IUndoRedoService } from '@univerjs/presets'
import type { ToolContext } from '../tools/read'
import { activeWorkbook } from '../tools/workbook'

export interface Boundary {
  /** The top undo entry before the step's changes were applied (null: empty stack). */
  before: object | null
  /** The top entry after: the step's own group. */
  after: object | null
  /** Undo entries the step added (normally 1; 0 when nothing undoable happened). */
  entries: number
  unitId: string
}

function injectorOf(ctx: ToolContext): Injector {
  return ctx.injector ?? (ctx.univerAPI as unknown as { _injector: Injector })._injector
}

function service(ctx: ToolContext) {
  return injectorOf(ctx).get(IUndoRedoService)
}

/** Marks the start of an apply; finish it with `endBoundary` right after. */
export function beginBoundary(ctx: ToolContext): { before: object | null; count: number; unitId: string } {
  const unitId = activeWorkbook(ctx.univerAPI).getId()
  const undo = service(ctx)
  return { before: (undo.pitchTopUndoElement() as object | null) ?? null, count: undo.getUndoRedoStatus(unitId).undos, unitId }
}

export function endBoundary(ctx: ToolContext, start: { before: object | null; count: number; unitId: string }): Boundary {
  const undo = service(ctx)
  const after = (undo.pitchTopUndoElement() as object | null) ?? null
  const count = undo.getUndoRedoStatus(start.unitId).undos
  // At the history limit the count stays the same while the top changes.
  const entries = after === start.before ? 0 : Math.max(1, count - start.count)
  return { before: start.before, after, entries, unitId: start.unitId }
}

export interface UndoStep {
  /** For messages, e.g. "step 2 (Pivot revenue…)". */
  label: string
  boundary: Boundary
}

export type UndoCheck = { ok: true } | { ok: false; reason: string }

/**
 * Whether the steps (in the order they were applied) can be undone safely now: the
 * newest step's entry must be the top of the stack, and each step must have started
 * where the previous one ended.
 */
export function checkUndo(ctx: ToolContext, steps: readonly UndoStep[]): UndoCheck {
  const live = steps.filter((s) => s.boundary.entries > 0)
  if (!live.length) return { ok: false, reason: 'No step of this task changed the workbook, so there is nothing to undo.' }
  const workbook = ctx.univerAPI.getActiveWorkbook()
  if (!workbook || workbook.getId() !== live[0].boundary.unitId) return { ok: false, reason: 'The task ran on another workbook, which is no longer open.' }
  const top = (service(ctx).pitchTopUndoElement() as object | null) ?? null
  const last = live[live.length - 1]
  if (top !== last.boundary.after) {
    return {
      ok: false,
      reason: `The workbook was changed (or something was undone) after ${last.label}. Undoing the task now would also undo that change, so nothing was undone. Undo your own changes first (Cmd/Ctrl+Z) or undo the steps one at a time.`,
    }
  }
  for (let i = live.length - 1; i > 0; i--) {
    const step = live[i]
    const previous = live[i - 1]
    if (step.boundary.before !== previous.boundary.after) {
      return {
        ok: false,
        reason: `The workbook was changed between ${previous.label} and ${step.label}. Undoing the whole task would also undo that change, so nothing was undone. You can still undo the later steps with Cmd/Ctrl+Z.`,
      }
    }
  }
  return { ok: true }
}

/** Undoes the steps newest first. Call `checkUndo` first; stops at the first entry that is not the expected one. */
export async function undoSteps(ctx: ToolContext, steps: readonly UndoStep[]): Promise<{ undone: number; error: string | null }> {
  const live = steps.filter((s) => s.boundary.entries > 0)
  const undo = service(ctx)
  let undone = 0
  for (let i = live.length - 1; i >= 0; i--) {
    const step = live[i]
    if ((undo.pitchTopUndoElement() as object | null) !== step.boundary.after) return { undone, error: `Stopped before ${step.label}: the undo history no longer matches.` }
    for (let n = 0; n < step.boundary.entries; n++) await ctx.univerAPI.undo()
    if ((undo.pitchTopUndoElement() as object | null) !== step.boundary.before) return { undone: undone + 1, error: `${step.label} could not be fully undone.` }
    undone++
  }
  return { undone, error: null }
}
