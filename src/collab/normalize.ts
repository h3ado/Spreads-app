/**
 * Turns a mutation that just ran on this replica into one that means the same on
 * every replica.
 *
 * - Styles: a cell's `s` may be an id into this workbook's style table, and ids
 *   are random per replica, so ids are replaced by the style object.
 * - New sheets carry the styles their cells use.
 * - Unmerging: Univer removes every merge intersecting the given ranges. The
 *   ranges are replaced (before the mutation runs) by the exact merges that will
 *   go, so the transform knows what was removed.
 * - Removing a sheet: its position is recorded in `meta` for the transforms.
 * - The params are deep-copied, detaching them from live model objects.
 */
import { CustomRangeType, type Workbook } from '@univerjs/presets'
import { clone, MUT, type Mut, type Range } from './ot/types'

type Matrix = Record<string, Record<string, Record<string, unknown> | null>>

const intersects = (a: Range, b: Range) => a.startRow <= b.endRow && b.startRow <= a.endRow && a.startColumn <= b.endColumn && b.startColumn <= a.endColumn

/** Runs before a local mutation executes; may rewrite its params in place and returns meta to keep. */
export function beforeMutation(workbook: Workbook, mut: { id: string; params: Record<string, unknown> }): Mut['meta'] | undefined {
  const params = mut.params as Record<string, any> // eslint-disable-line @typescript-eslint/no-explicit-any
  if (mut.id === MUT.removeSheet) {
    const index = workbook.getConfig().sheetOrder.indexOf(params.subUnitId)
    return index >= 0 ? { index } : undefined
  }
  if (mut.id === MUT.removeMerge) {
    const sheet = workbook.getSheetBySheetId(params.subUnitId)
    if (!sheet) return undefined
    const merges = sheet.getConfig().mergeData as Range[]
    const exact = merges.filter((merge) => (params.ranges as Range[]).some((range) => intersects(merge, range)))
    params.ranges = clone(exact)
  }
  return undefined
}

function resolveMatrix(workbook: Workbook, matrix: Matrix | undefined): Matrix | undefined {
  if (!matrix) return matrix
  const styles = workbook.getStyles()
  for (const columns of Object.values(matrix)) {
    for (const cell of Object.values(columns ?? {})) {
      if (cell && typeof cell.s === 'string') {
        const style = styles.get(cell.s)
        if (style) cell.s = clone(style) as unknown as Record<string, unknown>
        else delete cell.s
      }
    }
  }
  return matrix
}

/** A copy of `mut` with style ids replaced by style objects. */
export function resolveStyles(workbook: Workbook, mut: Mut): Mut {
  const copy: Mut = { id: mut.id, params: clone(mut.params), ...(mut.meta ? { meta: mut.meta } : {}) }
  if (mut.id === MUT.setValues) resolveMatrix(workbook, copy.params.cellValue)
  else if (mut.id === MUT.moveRange) {
    resolveMatrix(workbook, copy.params.from?.value)
    resolveMatrix(workbook, copy.params.to?.value)
  } else if (mut.id === MUT.insertSheet) {
    const styles = workbook.getStyles()
    const used: Record<string, unknown> = { ...(copy.params.styles ?? {}) }
    for (const columns of Object.values((copy.params.sheet?.cellData ?? {}) as Matrix)) {
      for (const cell of Object.values(columns ?? {})) {
        if (cell && typeof cell.s === 'string' && !used[cell.s]) {
          const style = styles.get(cell.s)
          if (style) used[cell.s] = clone(style)
        }
      }
    }
    if (Object.keys(used).length) copy.params.styles = used
  }
  return copy
}

/** Ids of the people a comment body @mentions (its MENTION custom ranges). */
export function mentionsIn(text: unknown): string[] {
  const ranges = (text as { customRanges?: Array<{ rangeType?: number; rangeId?: string }> } | null)?.customRanges ?? []
  return [...new Set(ranges.filter((range) => range.rangeType === CustomRangeType.MENTION && typeof range.rangeId === 'string').map((range) => range.rangeId as string))]
}

export function normalizeMutation(workbook: Workbook, mut: Mut, meta: Mut['meta'] | undefined): Mut {
  const out = resolveStyles(workbook, mut)
  if (meta) out.meta = meta
  // Comments carry who they mention, so the server can notify them (server/collab/hub.mjs).
  if (out.id === 'thread-comment.mutation.add-comment' && out.params.comment) out.params.comment.mentions = mentionsIn(out.params.comment.text)
  if (out.id === 'thread-comment.mutation.update-comment' && out.params.payload) out.params.payload.mentions = mentionsIn(out.params.payload.text)
  return out
}
