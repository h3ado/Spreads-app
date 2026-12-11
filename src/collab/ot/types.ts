/**
 * The unit of collaboration: one Univer mutation as it travels on the wire.
 * `meta` carries facts the transforms need that the mutation's own params lack
 * (e.g. the index a removed sheet had); mutation handlers never see it.
 */
export interface Mut {
  id: string
  // Univer mutation params are free-form JSON.
  // eslint-disable-next-line @typescript-eslint/no-explicit-any
  params: any
  meta?: {
    /** Position the sheet had (remove-sheet). */
    index?: number
    /**
     * Cells replayed after a local write: run them past the formula engine's
     * pre-mutation rewrite (executed with `fromChangeset`, which it skips).
     */
    quiet?: boolean
  }
}

export interface Range {
  startRow: number
  endRow: number
  startColumn: number
  endColumn: number
  rangeType?: number
  [key: string]: unknown
}

/**
 * Thrown when two concurrent mutations cannot be reconciled by a transform.
 * The client then reloads the server's state and replays its own pending
 * changes on top (src/collab/client.ts), which always converges.
 */
export class Untransformable extends Error {
  constructor(readonly local: string, readonly remote: string, reason: string) {
    super(`${local} vs ${remote}: ${reason}`)
    this.name = 'Untransformable'
  }
}

export const MUT = {
  setValues: 'sheet.mutation.set-range-values',
  insertRow: 'sheet.mutation.insert-row',
  insertCol: 'sheet.mutation.insert-col',
  removeRows: 'sheet.mutation.remove-rows',
  removeCol: 'sheet.mutation.remove-col',
  moveRows: 'sheet.mutation.move-rows',
  moveCols: 'sheet.mutation.move-columns',
  moveRange: 'sheet.mutation.move-range',
  reorderRange: 'sheet.mutation.reorder-range',
  addMerge: 'sheet.mutation.add-worksheet-merge',
  removeMerge: 'sheet.mutation.remove-worksheet-merge',
  insertSheet: 'sheet.mutation.insert-sheet',
  removeSheet: 'sheet.mutation.remove-sheet',
  renameSheet: 'sheet.mutation.set-worksheet-name',
  orderSheet: 'sheet.mutation.set-worksheet-order',
  rowHeight: 'sheet.mutation.set-worksheet-row-height',
  rowIsAutoHeight: 'sheet.mutation.set-worksheet-row-is-auto-height',
  rowAutoHeight: 'sheet.mutation.set-worksheet-row-auto-height',
  rowHidden: 'sheet.mutation.set-row-hidden',
  rowVisible: 'sheet.mutation.set-row-visible',
  rowData: 'sheet.mutation.set-row-data',
  colWidth: 'sheet.mutation.set-worksheet-col-width',
  colHidden: 'sheet.mutation.set-col-hidden',
  colVisible: 'sheet.mutation.set-col-visible',
  colData: 'sheet.mutation.set-col-data',
  rowCount: 'sheet.mutation.set-worksheet-row-count',
  colCount: 'sheet.mutation.set-worksheet-column-count',
  setNumfmt: 'sheet.mutation.set.numfmt',
  removeNumfmt: 'sheet.mutation.remove.numfmt',
} as const

export const clone = <T>(value: T): T => (value === undefined ? value : JSON.parse(JSON.stringify(value)))
