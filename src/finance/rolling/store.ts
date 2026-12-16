/**
 * The `SHEET_FIN_ROLLING_PLUGIN` store (eager: the resource must exist before a workbook loads).
 * Everything else about the rolling forecast loads on first use.
 */
import type { Injector } from '@univerjs/presets'
import { KeyedResourceStore } from '../../util/keyed-resource'
import { readSettings, type RollingSettings, ROLLING_RESOURCE, SET_ROLLING_MUTATION } from './model'

export function createRollingStore(injector: Injector): KeyedResourceStore<RollingSettings> {
  return new KeyedResourceStore<RollingSettings>(injector, {
    resource: ROLLING_RESOURCE,
    mutation: SET_ROLLING_MUTATION,
    read: (raw, key) => readSettings(raw, key),
    definition: (item) => JSON.stringify(item ? { keep: item.keepForecast } : null),
    max: 100,
  })
}
