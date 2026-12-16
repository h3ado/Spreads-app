/**
 * The `SHEET_FIN_BUDGETS_PLUGIN` store (eager: the resource must exist before a workbook loads).
 * Everything else about budgets loads on first use.
 */
import type { Injector } from '@univerjs/presets'
import { KeyedResourceStore } from '../../util/keyed-resource'
import { BUDGETS_RESOURCE, LIMITS, readItem, SET_BUDGETS_MUTATION } from './model'

export function createBudgetStore(injector: Injector): KeyedResourceStore<unknown> {
  return new KeyedResourceStore<unknown>(injector, {
    resource: BUDGETS_RESOURCE,
    mutation: SET_BUDGETS_MUTATION,
    read: (raw, key) => readItem(raw, key),
    definition: (item) => JSON.stringify(item),
    max: LIMITS.sections + LIMITS.templates + 4,
  })
}
