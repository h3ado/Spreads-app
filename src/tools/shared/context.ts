import { parseRect, type Rect, type SheetRect } from './cells'
import { activeTarget, clampRect, dataRegion, type Engine, fail, selectionOf, type Target, targetOf } from './sheet'
import type { ToolState } from './state'

/** What every tool command needs: the engine and the tools' saved state. */
export interface ToolContext {
  engine: Engine
  state: ToolState
}

export type RangeInput = string | Rect | undefined

/** The sheet in view, or an error the user can read when no workbook is open. */
export function requireTarget(context: ToolContext): Target {
  return activeTarget(context.engine) ?? fail('No sheet is open.')
}

/**
 * Resolves a tool's range argument: an A1 reference (optionally with a sheet
 * name), a rectangle, or nothing for "the selection, grown to its data region".
 */
export function resolveRange(context: ToolContext, input: RangeInput, options: { expand?: boolean } = {}): { target: Target; rect: Rect } {
  let target = requireTarget(context)
  let rect: Rect | null
  if (typeof input === 'string') {
    const parsed: SheetRect | null = parseRect(input)
    if (!parsed) fail(`"${input}" is not a valid range.`)
    if (parsed.sheet !== undefined) target = targetOf(context.engine, parsed.sheet) ?? fail(`There is no sheet named "${parsed.sheet}".`)
    rect = clampRect(target.sheet, parsed)
  } else if (input) rect = clampRect(target.sheet, input)
  else {
    const selection = selectionOf(context.engine) ?? fail('Select a cell in your data first.')
    rect = clampRect(target.sheet, options.expand === false ? selection : dataRegion(target, selection))
  }
  return { target, rect: rect ?? fail('The range is outside the sheet.') }
}

/** The range a dialog proposes when it opens. */
export function defaultRange(context: ToolContext): { target: Target; rect: Rect } | null {
  try {
    return resolveRange(context, undefined)
  } catch {
    return null
  }
}
