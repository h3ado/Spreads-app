/**
 * Workbook flags Excel keeps in the file and this app now sets: "read-only recommended" (Review ›
 * Always Open Read-Only). Kept in a plugin resource, so it is saved in .sheet files, changed by an
 * undoable mutation that marks the document unsaved, and written to xlsx as
 * `<fileSharing readOnlyRecommended="1"/>` (src/io/xlsx/view.ts).
 */
import type { Injector } from '@univerjs/presets'
import { ResourceStore } from '../workbook/store'

/** Stored in files: never rename. */
export const FLAGS_RESOURCE = 'SHEET_XL_FLAGS_PLUGIN' as const

export interface WorkbookFlags {
  version: 1
  readOnlyRecommended: boolean
}

export const readFlags = (raw: unknown): WorkbookFlags => ({ version: 1, readOnlyRecommended: (raw as { readOnlyRecommended?: unknown } | null)?.readOnlyRecommended === true })

export class ReadOnlyFlag {
  private readonly store: ResourceStore<WorkbookFlags>

  constructor(injector: Injector) {
    this.store = new ResourceStore<WorkbookFlags>(injector, {
      name: FLAGS_RESOURCE,
      mutationId: 'xl.mutation.set-flags',
      empty: () => ({ version: 1, readOnlyRecommended: false }),
      read: readFlags,
      isEmpty: (state) => !state.readOnlyRecommended,
    })
  }

  get(unitId: string): boolean {
    return this.store.get(unitId).readOnlyRecommended
  }

  set(unitId: string, on: boolean): boolean {
    return this.store.set(unitId, { version: 1, readOnlyRecommended: on })
  }

  subscribe(listener: () => void): () => void {
    return this.store.subscribe(listener)
  }

  dispose(): void {
    this.store.dispose()
  }
}
