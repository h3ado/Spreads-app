/**
 * Live scenario sets and saved tornados with the workbook: the `SHEET_FIN_SCENARIOS_PLUGIN`
 * resource, `{ version: 1, items: { [id]: set | tornado } }`, changed only by the keyed
 * mutation `finance.scenarios.mutation.set` (one item at a time; keyed per item in
 * collaboration through the `finance.` prefix).
 */
import type { Injector } from '@univerjs/presets'
import { KeyedResourceStore } from '../../util/keyed-resource'
import { itemDefinition, readItem, SCENARIOS_RESOURCE, type SavedTornado, type ScenarioItem, type ScenarioSet, SET_SCENARIO_ITEM_MUTATION } from './model'

export class ScenarioStore extends KeyedResourceStore<ScenarioItem> {
  constructor(injector: Injector) {
    super(injector, {
      resource: SCENARIOS_RESOURCE,
      mutation: SET_SCENARIO_ITEM_MUTATION,
      read: readItem,
      definition: itemDefinition,
      max: 200,
    })
  }

  sets(unitId: string): ScenarioSet[] {
    return this.list(unitId).map(([, item]) => item).filter((item): item is ScenarioSet => item.kind === 'set')
  }

  /** The workbook's scenario set (the app works with one per workbook; the block's names are shared). */
  primary(unitId: string): ScenarioSet | null {
    return this.sets(unitId)[0] ?? null
  }

  tornados(unitId: string): SavedTornado[] {
    return this.list(unitId).map(([, item]) => item).filter((item): item is SavedTornado => item.kind === 'tornado')
  }
}
